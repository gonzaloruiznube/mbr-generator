"""
MBR Generator — Web App
Upload DOCX + XLSX source files, select a month, and generate the MBR automatically.
"""

import os
import re
import tempfile
from datetime import datetime

from flask import Flask, render_template, request, jsonify, send_file
import docx
import openpyxl

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024  # 50 MB max

MONTH_NAMES = {
    1: "January", 2: "February", 3: "March", 4: "April",
    5: "May", 6: "June", 7: "July", 8: "August",
    9: "September", 10: "October", 11: "November", 12: "December",
}

MONTH_NAMES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril",
    5: "Mayo", 6: "Junio", 7: "Julio", 8: "Agosto",
    9: "Septiembre", 10: "Octubre", 11: "Noviembre", 12: "Diciembre",
}


# ---------------------------------------------------------------------------
# DOCX Parser
# ---------------------------------------------------------------------------

def extract_docx_paragraphs(file_path):
    """Return list of (index, style, text) for non-empty paragraphs."""
    doc = docx.Document(file_path)
    paragraphs = []
    for i, para in enumerate(doc.paragraphs):
        if para.text.strip():
            paragraphs.append((i, para.style.name, para.text.strip()))
    return paragraphs


def find_month_section(paragraphs, month, year):
    """Find the paragraph range that corresponds to the target month's MBR."""
    month_en = MONTH_NAMES[month]
    month_es = MONTH_NAMES_ES[month]
    target_patterns = [
        f"MBR SMB MX - {month_en} {year}",
        f"MBR SMB MX - {month_es} {year}",
        f"{month_en} {year}",
        f"{month_es} {year}",
    ]

    start_idx = None
    for i, (idx, style, text) in enumerate(paragraphs):
        if style == "Title":
            for pattern in target_patterns:
                if pattern.lower() in text.lower():
                    start_idx = i
                    break
        if start_idx is not None:
            break

    if start_idx is None:
        return paragraphs  # fallback: return all

    # Find end: next "Title" that looks like another MBR or year header
    end_idx = len(paragraphs)
    for i in range(start_idx + 3, len(paragraphs)):
        idx, style, text = paragraphs[i]
        if style == "Title" and re.search(r"\b20\d{2}\b", text) and i > start_idx + 5:
            # Check if it's a different month/year section
            is_same = False
            for pattern in target_patterns:
                if pattern.lower() in text.lower():
                    is_same = True
                    break
            if not is_same:
                end_idx = i
                break

    return paragraphs[start_idx:end_idx]


def extract_kpis_from_section(paragraphs):
    """Extract key metrics from paragraphs using regex patterns."""
    full_text = "\n".join([text for _, _, text in paragraphs])

    kpis = {}

    # Branded Searches
    m = re.search(r"Branded Searches[:\s]*([0-9.,]+\s*K?)", full_text, re.IGNORECASE)
    if m:
        kpis["branded_searches"] = m.group(1).strip()

    bs_detail = re.search(
        r"Branded Searches[^)]*?(\+?\-?\d+%?\s*vs\s*Budget[^)]*?\+?\-?\d+%?\s*MoM[^)]*?\+?\-?\d+%?\s*YoY)",
        full_text, re.IGNORECASE
    )
    if not bs_detail:
        bs_detail = re.search(
            r"BS[:\s]*[0-9.,]+\s*K?\s*\(([^)]+)\)", full_text
        )

    # New Payments
    m = re.search(r"New Payments \(NPs?\)[:\s]*(\d[\d,]*)", full_text, re.IGNORECASE)
    if m:
        kpis["total_nps"] = m.group(1).strip()

    # Branded NPs
    m = re.search(r"Branded NPs[^:]*[:\s]*(\d[\d,]*)", full_text, re.IGNORECASE)
    if m:
        kpis["branded_nps"] = m.group(1).strip()

    # Non-Branded NPs
    m = re.search(r"Non-Branded NPs?[:\s]*(\d[\d,]*)", full_text, re.IGNORECASE)
    if m:
        kpis["non_branded_nps"] = m.group(1).strip()

    # New Sellers
    m = re.search(r"New Sellers \(NS\)[:\s]*(\d[\d,]*)", full_text, re.IGNORECASE)
    if not m:
        m = re.search(r"NSs?[:\s]*(\d[\d,]*)\s", full_text)
    if m:
        kpis["new_sellers"] = m.group(1).strip()

    # Merchant Base
    m = re.search(r"Merchant Base[:\s]*([0-9.,]+)", full_text, re.IGNORECASE)
    if m:
        kpis["merchant_base"] = m.group(1).strip()

    # Channel NPs
    channels = {}
    for pattern, key in [
        (r"Affiliates[:\s]*(\d[\d,]*)\s*NPs?", "affiliates"),
        (r"Perf(?:ormance)?\.?\s*Brand[^:]*?(\d{2,})\s*NPs?", "perf_brand"),
        (r"Organic Growth[:\s]*(\d[\d,]*)\s*NPs?", "organic_growth"),
        (r"Perf(?:ormance)?\.?\s*No[\s-]*Brand[:\s]*(\d[\d,]*)\s*NPs?", "perf_nobrand"),
    ]:
        m = re.search(pattern, full_text, re.IGNORECASE)
        if m:
            channels[key] = m.group(1).strip()
    kpis["channels"] = channels

    return kpis


def extract_sections_text(paragraphs):
    """Extract the TL;DR, Brand & Comms, Acquisition, and Lifecycle sections as raw text blocks."""
    sections = {
        "tldr": [],
        "brand_comms": [],
        "acquisition": [],
        "lifecycle": [],
        "backup": [],
    }

    current_section = None
    for idx, style, text in paragraphs:
        text_lower = text.lower()

        # Detect section boundaries
        if "tl;dr" in text_lower or "executive summary" in text_lower:
            current_section = "tldr"
            continue
        if "brand & comms" in text_lower or "brand awareness" in text_lower:
            if "heading" in style.lower() or "title" in style.lower():
                current_section = "brand_comms"
                continue
        if "acquisition" in text_lower and ("growth" in text_lower or "heading" in style.lower()):
            current_section = "acquisition"
            continue
        if "lifecycle" in text_lower or "product marketing" in text_lower:
            if "heading" in style.lower() or "title" in style.lower():
                current_section = "lifecycle"
                continue
        if "back-up" in text_lower or "backup" in text_lower:
            current_section = "backup"
            continue

        if current_section:
            sections[current_section].append(text)

    return sections


# ---------------------------------------------------------------------------
# XLSX Parser
# ---------------------------------------------------------------------------

def extract_budget_data(file_path, month, year):
    """Extract budget/target data from WBR Excel for the given month."""
    wb = openpyxl.load_workbook(file_path, data_only=True)
    budget_data = {}

    if "Budget" in wb.sheetnames:
        ws = wb["Budget"]
        target_date_str = f"{year}-{month:02d}-01"
        for row in ws.iter_rows(min_row=3, max_row=ws.max_row, values_only=False):
            vals = [c.value for c in row]
            # Look for rows matching the target month
            month_val = vals[11] if len(vals) > 11 else None
            if month_val and hasattr(month_val, "month"):
                if month_val.month == month and month_val.year == year:
                    group = vals[10] if len(vals) > 10 else ""
                    if group and isinstance(group, str):
                        budget_data[group] = {
                            "branded_searches": vals[12] if len(vals) > 12 else None,
                            "trials": vals[13] if len(vals) > 13 else None,
                            "nps": vals[14] if len(vals) > 14 else None,
                            "churn": vals[15] if len(vals) > 15 else None,
                        }

    wb.close()
    return budget_data


# ---------------------------------------------------------------------------
# MBR Generator
# ---------------------------------------------------------------------------

def generate_mbr(docx_path, xlsx_path, month, year):
    """Main function: parse sources and generate the MBR markdown."""
    month_name = MONTH_NAMES[month]

    # Parse DOCX
    all_paragraphs = extract_docx_paragraphs(docx_path)
    section_paragraphs = find_month_section(all_paragraphs, month, year)
    kpis = extract_kpis_from_section(section_paragraphs)
    sections = extract_sections_text(section_paragraphs)

    # Parse XLSX
    budget = {}
    if xlsx_path:
        try:
            budget = extract_budget_data(xlsx_path, month, year)
        except Exception:
            budget = {}

    # Build markdown
    md = build_markdown(month_name, year, kpis, sections, budget)
    return md


def _bullets(lines):
    """Convert a list of text lines into markdown bullet points."""
    result = []
    for line in lines:
        line = line.strip()
        if not line:
            continue
        if line.startswith("-") or line.startswith("•") or line.startswith("✅") or line.startswith("❌"):
            result.append(f"- {line.lstrip('-•✅❌ ').strip()}")
        else:
            result.append(f"- {line}")
    return "\n".join(result)


def _extract_subsections(lines):
    """Try to split a lever's lines into Results, Gap, Moving Forward."""
    results_lines = []
    gap_lines = []
    forward_lines = []
    current = results_lines

    for line in lines:
        ll = line.lower().strip()
        if "gap" in ll and ("hypothesis" in ll or "hipótesis" in ll or ll.startswith("gap")):
            current = gap_lines
            continue
        if "moving forward" in ll or "next step" in ll or "moving fwd" in ll:
            current = forward_lines
            continue
        if ll.startswith("results") or ll.startswith("result"):
            current = results_lines
            continue
        current.append(line)

    return results_lines, gap_lines, forward_lines


def build_markdown(month_name, year, kpis, sections, budget):
    """Assemble the final MBR markdown document."""

    # Executive Summary KPIs
    bs = kpis.get("branded_searches", "—")
    nps = kpis.get("total_nps", "—")
    branded_nps = kpis.get("branded_nps", "—")
    non_branded_nps = kpis.get("non_branded_nps", "—")
    ns = kpis.get("new_sellers", "—")
    mb = kpis.get("merchant_base", "—")
    channels = kpis.get("channels", {})

    # TL;DR text
    tldr_text = "\n".join(sections.get("tldr", [])) or "*No TL;DR section found in source document.*"

    # Per-lever sections
    def format_lever(name, lines):
        results, gap, forward = _extract_subsections(lines)
        results_md = _bullets(results) if results else "- *Data pending manual input.*"
        gap_md = _bullets(gap) if gap else "- *No data available in source documents.*"
        forward_md = _bullets(forward) if forward else "- *No data available in source documents.*"
        return f"""### {name}

#### Title

*[Auto-extracted summary — review and refine]*

#### Results

{results_md}

#### Gap & Hypothesis

{gap_md}

#### Moving Forward

{forward_md}"""

    bc_section = format_lever(
        "1. Brand & Comms",
        sections.get("brand_comms", []) or sections.get("backup", [])
    )
    acq_section = format_lever(
        "2. Acquisition (Growth)",
        sections.get("acquisition", [])
    )
    lc_section = format_lever(
        "3. Product Marketing & Lifecycle",
        sections.get("lifecycle", [])
    )

    md = f"""# MBR SMB MX — {month_name} {year}

## Monthly Business Review — SMBs Mexico | {month_name} {year}

---

## Executive Summary — KPI Overview

| Metric | {month_name} {year} | vs Budget | MoM | YoY |
|---|---|---|---|---|
| Branded Searches | {bs} | — | — | — |
| New Payments (NPs) | {nps} | — | — | — |
| Branded NPs | {branded_nps} | — | — | — |
| Non-Branded NPs | {non_branded_nps} | — | — | — |
| New Sellers (NS) | {ns} | — | — | — |
| Merchant Base | {mb} | — | — | — |

**NP Breakdown by Channel:**

| Channel | NPs | vs Target | MoM | YoY |
|---|---|---|---|---|
| Performance Brand | {channels.get('perf_brand', '—')} | — | — | — |
| Affiliates | {channels.get('affiliates', '—')} | — | — | — |
| Organic Growth | {channels.get('organic_growth', '—')} | — | — | — |
| Performance No-Brand | {channels.get('perf_nobrand', '—')} | — | — | — |

---

## TL;DR

{tldr_text}

---

{bc_section}

---

{acq_section}

---

{lc_section}

---

*Document auto-generated on {datetime.now().strftime('%Y-%m-%d %H:%M')}. Review all extracted data for accuracy and fill in missing comparisons (MoM / YoY / vs Budget).*
"""
    return md


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------

@app.route("/")
def index():
    return render_template("index.html")


@app.route("/generate", methods=["POST"])
def generate():
    month = int(request.form.get("month", 1))
    year = int(request.form.get("year", 2026))

    docx_file = request.files.get("docx_file")
    xlsx_file = request.files.get("xlsx_file")

    if not docx_file:
        return jsonify({"error": "El archivo DOCX del MBR es obligatorio."}), 400

    # Save uploaded files to temp
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp_docx:
        docx_file.save(tmp_docx)
        docx_path = tmp_docx.name

    xlsx_path = None
    if xlsx_file and xlsx_file.filename:
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp_xlsx:
            xlsx_file.save(tmp_xlsx)
            xlsx_path = tmp_xlsx.name

    try:
        md_content = generate_mbr(docx_path, xlsx_path, month, year)
    except Exception as e:
        return jsonify({"error": f"Error procesando archivos: {str(e)}"}), 500
    finally:
        os.unlink(docx_path)
        if xlsx_path:
            os.unlink(xlsx_path)

    return jsonify({
        "markdown": md_content,
        "filename": f"MBR_{MONTH_NAMES[month]}_{year}_MX.md",
    })


@app.route("/download", methods=["POST"])
def download():
    md_content = request.form.get("markdown", "")
    filename = request.form.get("filename", "MBR.md")

    with tempfile.NamedTemporaryFile(mode="w", suffix=".md", delete=False, encoding="utf-8") as tmp:
        tmp.write(md_content)
        tmp_path = tmp.name

    return send_file(
        tmp_path,
        as_attachment=True,
        download_name=filename,
        mimetype="text/markdown",
    )


if __name__ == "__main__":
    import os as _os
    debug = _os.environ.get("FLASK_DEBUG", "1") == "1"
    port = int(_os.environ.get("PORT", 5050))
    app.run(debug=debug, host="0.0.0.0", port=port)
