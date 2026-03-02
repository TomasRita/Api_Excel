from flask import Blueprint, request, send_file, jsonify
from datetime import datetime
from io import BytesIO
from app.models.schemas import ExcelRequest, ColumnConfig
from app.services.excel_service import build_excel
from pydantic import ValidationError

excel_bp = Blueprint("excel", __name__)

@excel_bp.route("/dynamic", methods=["POST"])
def generate_excel():
    # espera JSON com title, columns, rows, optional error_field, palette
    try:
        payload = request.get_json(force=True)
        # valida com pydantic
        req = ExcelRequest(**payload)
    except ValidationError as e:
        return jsonify({"error": "validation_error", "details": e.errors()}), 400
    except Exception as e:
        return jsonify({"error": "invalid_json", "details": str(e)}), 400

    try:
        buf = build_excel(
            title=req.title,
            columns=[c.dict() for c in req.columns],
            rows=req.rows,
            error_field=req.error_field,
            palette=req.palette,
        )
    except Exception as e:
        # log simples no stdout (ver logs do cPanel)
        print("ERRO AO GERAR EXCEL:", e)
        return jsonify({"error": "generate_failed", "details": str(e)}), 500

    filename = f"{req.title}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"

    # send_file aceita file-like; buff deve estar no inicio
    buf.seek(0)
    return send_file(
        buf,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )