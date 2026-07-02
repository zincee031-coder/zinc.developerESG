# -*- coding: utf-8 -*-
import json, sys
sys.path.insert(0, "/tmp/flask_pkgs")
import os
from flask import Flask, jsonify, request, send_file, render_template
from io import BytesIO
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

app = Flask(__name__)
DATA_DIR = os.path.join(os.path.dirname(__file__), "data")

def load_json(name):
    with open(os.path.join(DATA_DIR, name), "r", encoding="utf-8") as f:
        return json.load(f)

@app.route("/")
def index():
    return render_template("index.html")

# ── API: Industries ──
@app.route("/api/industries")
def api_industries():
    return jsonify(load_json("industries.json"))

# ── API: GRI Standards ──
@app.route("/api/gri-standards")
def api_gri_standards():
    return jsonify(load_json("gri_standards.json"))

# ── API: GRI Details ──
@app.route("/api/gri-details")
def api_gri_details():
    return jsonify(load_json("gri_details.json"))

# ── API: Industry → GRI ──
@app.route("/api/industry-gri")
def api_industry_gri():
    return jsonify(load_json("industry_gri_mapping.json"))

# ── API: Filtered GRI for an industry ──
@app.route("/api/industry/<industry_id>/gri")
def api_industry_gri_filter(industry_id):
    mapping = load_json("industry_gri_mapping.json")
    standards = load_json("gri_standards.json")
    details = load_json("gri_details.json")
    if industry_id not in mapping:
        return jsonify({"error": "Industry not found"}), 404
    gri_ids = mapping[industry_id]
    result = []
    for gid in gri_ids:
        if gid in standards:
            s = standards[gid]
            d = details.get(gid, {})
            result.append({
                "id": gid,
                "number": s["number"],
                "name": s["name"],
                "name_cn": s["name_cn"],
                "category": s["category"],
                "category_en": s["category_en"],
                "definition": d.get("definition", ""),
                "definition_en": d.get("definition_en", ""),
                "industry_significance": d.get("industry_significance", ""),
                "risk_context": d.get("risk_context", ""),
                "data_source": d.get("data_source", ""),
                "calculation_method": d.get("calculation_method", ""),
                "applicable_industries": d.get("applicable_industries", ""),
                "related_regulations": d.get("related_regulations", ""),
                "related_ratings": d.get("related_ratings", ""),
            })
    return jsonify(result)

# ── API: Export Excel ──
@app.route("/api/industry/<industry_id>/export-excel")
def api_export_excel(industry_id):
    mapping = load_json("industry_gri_mapping.json")
    standards = load_json("gri_standards.json")
    details = load_json("gri_details.json")
    industries = load_json("industries.json")
    if industry_id not in mapping:
        return jsonify({"error": "Industry not found"}), 404

    ind_name = next((i["name"] for i in industries if i["id"] == industry_id), industry_id)
    gri_ids = mapping[industry_id]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"{ind_name}数据采集表"

    # Styles
    header_font = Font(name="Microsoft YaHei", bold=True, size=11, color="FFFFFF")
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_font = Font(name="Microsoft YaHei", size=10)
    cell_align = Alignment(vertical="top", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )
    cat_fill = PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid")

    headers = ["GRI编号", "指标名称（中文）", "指标解释", "指标定义", "行业意义",
               "关联风险", "数据来源", "数据负责人", "实际数据",
               "是否披露", "披露渠道", "备注"]

    # Title row
    ws.merge_cells("A1:L1")
    title_cell = ws["A1"]
    title_cell.value = f"{ind_name}行业 - GRI数据采集表"
    title_cell.font = Font(name="Microsoft YaHei", bold=True, size=14, color="2F5496")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 36

    # Header row
    for col_idx, header in enumerate(headers, 1):
        cell = ws.cell(row=2, column=col_idx, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border
    ws.row_dimensions[2].height = 30

    # Data rows
    row = 3
    current_category = ""
    for gid in gri_ids:
        if gid not in standards:
            continue
        s = standards[gid]
        d = details.get(gid, {})

        # Category separator
        if s["category"] != current_category:
            current_category = s["category"]
            ws.merge_cells(f"A{row}:L{row}")
            cat_cell = ws.cell(row=row, column=1, value=f"── {current_category} ──")
            cat_cell.font = Font(name="Microsoft YaHei", bold=True, size=10, color="2F5496")
            cat_cell.fill = cat_fill
            cat_cell.alignment = Alignment(horizontal="center", vertical="center")
            for c in range(1, 13):
                ws.cell(row=row, column=c).border = thin_border
                ws.cell(row=row, column=c).fill = cat_fill
            ws.row_dimensions[row].height = 24
            row += 1

        values = [
            s["number"],
            s["name_cn"],
            d.get("definition", ""),
            d.get("definition_en", ""),
            d.get("industry_significance", ""),
            d.get("risk_context", ""),
            d.get("data_source", ""),
            "",  # 数据负责人
            "",  # 实际数据
            "",  # 是否披露
            "",  # 披露渠道
            "",  # 备注
        ]
        for col_idx, val in enumerate(values, 1):
            cell = ws.cell(row=row, column=col_idx, value=val)
            cell.font = cell_font
            cell.alignment = cell_align
            cell.border = thin_border
        ws.row_dimensions[row].height = 60
        row += 1

    # Column widths
    widths = [12, 22, 30, 30, 30, 28, 20, 14, 16, 12, 18, 18]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + i)].width = w

    output = BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"{ind_name}_GRI数据采集表.xlsx",
    )

# ── API: SASB References ──
@app.route("/api/sasb-references")
def api_sasb():
    return jsonify(load_json("sasb_references.json"))

# ── API: CDP Reference ──
@app.route("/api/cdp-reference")
def api_cdp():
    return jsonify(load_json("cdp_reference.json"))

# ── API: Risk Alerts ──
@app.route("/api/risk-alerts")
def api_risk_alerts():
    return jsonify(load_json("risk_alerts.json"))

# ── API: Benchmark Cases ──
@app.route("/api/benchmark-cases")
def api_benchmark_cases():
    return jsonify(load_json("benchmark_cases.json"))

# ── API: Report Outline ──
@app.route("/api/report-outline")
def api_report_outline():
    return jsonify(load_json("report_outline.json"))

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=5001, debug=True)
