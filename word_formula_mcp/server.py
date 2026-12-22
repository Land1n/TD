"""MCP server for inserting OMML formulas into Word documents.

Tools:
- insert_formula: insert a formula at a placeholder [формула] or at end of doc
- list_formula_placeholders: find all [формула] markers

Uses python-docx OMML (low-level) for proper formula insertion.
"""
import json
import sys
import traceback
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt

from mcp.server.mcpserver import MCPServer

# ---------------------------------------------------------------------------

M = MCPServer(name="wordformula", instructions="Insert OMML formulas into Word documents")

# ---- helpers --------------------------------------------------------------

MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
M_NS = {"m": MATH_NS}


def _oMath_para():
    """Create an <m:oMathPara> with one empty <m:oMath>."""
    oMathPara = OxmlElement("m:oMathPara")
    oMath = OxmlElement("m:oMath")
    oMathPara.append(oMath)
    return oMathPara, oMath


def _add_r(oMath, text, bold=False, italic=False, sz=28):
    """Add a run <m:r> with text <m:t> inside oMath."""
    r = OxmlElement("m:r")
    rPr = OxmlElement("m:rPr")
    if bold:
        b = OxmlElement("m:b")
        rPr.append(b)
    if italic:
        i = OxmlElement("m:i")
        rPr.append(i)
    sz_el = OxmlElement("m:sz")
    sz_el.set(qn("m:val"), str(sz))
    rPr.append(sz_el)
    rFont = OxmlElement("m:rFont")
    rFont.set(qn("m:val"), "Cambria Math")
    rPr.append(rFont)
    r.append(rPr)
    t = OxmlElement("m:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    r.append(t)
    oMath.append(r)


def _add_frac(oMath, num_text, den_text):
    """Add a fraction <m:f> with numerator and denominator as simple text."""
    f = OxmlElement("m:f")
    num = OxmlElement("m:num")
    num_r = OxmlElement("m:r")
    t = OxmlElement("m:t")
    t.text = num_text
    num_r.append(t)
    num.append(num_r)
    f.append(num)
    den = OxmlElement("m:den")
    den_r = OxmlElement("m:r")
    t = OxmlElement("m:t")
    t.text = den_text
    den_r.append(t)
    den.append(den_r)
    f.append(den)
    oMath.append(f)


def _add_rad(oMath, deg_text, rad_text):
    """Add a radical <m:rad>."""
    rad = OxmlElement("m:rad")
    radPr = OxmlElement("m:radPr")
    deg = OxmlElement("m:deg")
    deg_r = OxmlElement("m:r")
    t = OxmlElement("m:t")
    t.text = deg_text
    deg_r.append(t)
    deg.append(deg_r)
    radPr.append(deg)
    rad.append(radPr)
    e = OxmlElement("m:e")
    e_r = OxmlElement("m:r")
    t = OxmlElement("m:t")
    t.text = rad_text
    e_r.append(t)
    e.append(e_r)
    rad.append(e)
    oMath.append(rad)


def _add_subsup(oMath, base_text, sub_text=None, sup_text=None):
    """Add a sub/superscript <m:sSub>, <m:sSup>, or <m:sSubSup>."""
    if sub_text and sup_text:
        s = OxmlElement("m:sSubSup")
    elif sub_text:
        s = OxmlElement("m:sSub")
    else:
        s = OxmlElement("m:sSup")
    e = OxmlElement("m:e")
    e_r = OxmlElement("m:r")
    t = OxmlElement("m:t")
    t.text = base_text
    e_r.append(t)
    e.append(e_r)
    s.append(e)
    if sub_text:
        sub = OxmlElement("m:sub")
        sub_r = OxmlElement("m:r")
        t = OxmlElement("m:t")
        t.text = sub_text
        sub_r.append(t)
        sub.append(sub_r)
        s.append(sub)
    if sup_text:
        sup = OxmlElement("m:sup")
        sup_r = OxmlElement("m:r")
        t = OxmlElement("m:t")
        t.text = sup_text
        sup_r.append(t)
        sup.append(sup_r)
        s.append(sup)
    oMath.append(s)


# ---- preset formulas ------------------------------------------------------

FORMULAS = {
    "1.1": {
        "description": "P1 = P_вх·1/2, P2 = P_вх·1/4, P3 = P_вх·1/8, P4 = P_вх·1/8",
        "build": lambda om: (
            _add_subsup(om, "P", "1"),
            _add_r(om, " = "),
            _add_subsup(om, "P", "вх"),
            _add_r(om, " × "),
            (_add_r(om, "1/2") or _add_r(om, "½")),
        ),
    },
    "1.2": {
        "description": "ρ = √2 · Z₀ ≈ 70,71 Ом",
        "build": lambda om: (
            _add_r(om, "ρ"),
            _add_r(om, " = "),
            # sqrt(2)
            (lambda: _add_rad(om, "2", "2"))(),
            _add_r(om, " · "),
            _add_subsup(om, "Z", "0"),
            _add_r(om, " ≈ 70,71 Ом"),
        ),
    },
    "1.3": {
        "description": "λ_g = c / (f₀√ε_eff), L = λ_g / 4",
        "build": lambda om: (
            _add_subsup(om, "λ", "g"),
            _add_r(om, " = "),
            _add_r(om, "c"),
            _add_r(om, " / "),
            _add_r(om, "("),
            _add_subsup(om, "f", "0"),
            _add_r(om, "√"),
            _add_subsup(om, "ε", "eff"),
            _add_r(om, ")"),
            _add_r(om, ", "),
            _add_r(om, "L = "),
            _add_subsup(om, "λ", "g"),
            _add_r(om, " / 4"),
        ),
    },
}

# ---- MCP tools ------------------------------------------------------------

M = MCPServer(name="wordformula", instructions="Insert OMML formulas into Word documents")


@M.tool()
async def list_formula_placeholders(docx_path: str) -> list[dict]:
    """Find all [формула] markers in the document."""
    doc = Document(docx_path)
    out = []
    for i, p in enumerate(doc.paragraphs):
        if "[формула]" in p.text:
            out.append({"paragraph_index": i, "text": p.text[:120]})
    return out


@M.tool()
async def insert_formula(docx_path: str, formula_key: str, at_placeholder: bool = True) -> dict:
    """
    Insert a preset formula into the document.

    formula_key: "1.1", "1.2", "1.3"
    at_placeholder: if True, replace first [формула] marker; else append at end.
    """
    if formula_key not in FORMULAS:
        return {"ok": False, "error": f"Unknown formula_key: {formula_key}"}

    doc = Document(docx_path)
    target_para = None

    if at_placeholder:
        for p in doc.paragraphs:
            if "[формула]" in p.text:
                target_para = p
                break

    if target_para is None:
        # append at end
        target_para = doc.add_paragraph()

    # Clear the placeholder text if present
    if "[формула]" in target_para.text:
        for run in list(target_para.runs):
            run._element.getparent().remove(run._element)

    # Build OMML
    oMathPara, oMath = _oMath_para()
    FORMULAS[formula_key]["build"](oMath)

    # Insert the oMathPara into the paragraph's XML
    target_para._element.append(oMathPara)

    doc.save(docx_path)
    return {"ok": True, "formula": formula_key, "paragraph_index": doc.paragraphs.index(target_para)}


def main():
    M.run("stdio")


if __name__ == "__main__":
    main()