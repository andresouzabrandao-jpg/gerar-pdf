"""
server.py — Cuidado Materno  |  Isa Bonfiglioli
Inicie com:  python server.py
Acesse em:   http://localhost:5000
"""

from flask import Flask, request, jsonify, send_file, send_from_directory
import os, sys, tempfile, traceback

BASE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, BASE)

from gerar_pdf import generate_pdf, PHASE_MAP, CRITICAL_POINTS_MAP, ALERT_STYLES
from reportlab.lib import colors

app = Flask(__name__, static_folder="web", static_url_path="")

COVER_PDF = os.path.join(BASE, "assets", "capa_template.pdf")
LOGO_PNG  = os.path.join(BASE, "assets", "logo_transparent.png")

PLAN_DESC = {
    "Pontual":    "Consulta única com orientações para o momento atual.",
    "Trimestral": "Acompanhamento a cada 3 meses com monitoramento de exames entre as consultas.",
    "Semestral":  "Acompanhamento contínuo por 6 meses com monitoramento glicêmico e de exames entre as consultas.",
}

def build_patient(data):
    phase_str = data.get("phase", "1º Trimestre").strip()
    phase_index, phase_desc = PHASE_MAP.get(phase_str, (0, ""))
    critical_points = CRITICAL_POINTS_MAP.get(phase_str, [])

    exams  = [(e.strip(), False) for e in data.get("exams", []) if e.strip()]

    alerts = []
    for i, a in enumerate(data.get("alerts", [])[:3]):
        if not a.get("title","").strip(): continue
        style = ALERT_STYLES[i % len(ALERT_STYLES)]
        alerts.append({"title": a["title"], "text": a.get("text",""), **style})

    plan_type = data.get("plan_type", "Trimestral").strip()

    def items(cat):
        return [i["text"] for i in data.get("plan_items", [])
                if i.get("category") == cat and i.get("text","").strip()]

    steps = [(i.get("label",""), i.get("text",""))
             for i in data.get("plan_items", [])
             if i.get("category") == "Passo do Plano" and i.get("text","").strip()]

    name = data.get("name","Paciente").strip()
    age  = data.get("age")
    return {
        "id":                data.get("id","PAC000"),
        "name":              name,
        "first_name":        name.split()[0],
        "age":               int(age) if age else None,
        "phase":             phase_str,
        "phase_index":       phase_index,
        "weeks":             int(data.get("weeks") or 0),
        "date":              data.get("date",""),
        "nutritionist":      "Isa Bonfiglioli",
        "welcome_msg":       data.get("welcome_msg",""),
        "phase_description": phase_desc,
        "critical_points":   critical_points,
        "exams":             exams,
        "alerts":            alerts,
        "plan": {
            "type":             plan_type,
            "desc":             PLAN_DESC.get(plan_type, ""),
            "supplements":      items("Suplementação"),
            "food_adjustments": items("Alimentação"),
            "monitored_exams":  items("Exame Monitorar"),
            "steps":            steps,
        },
    }

@app.route("/")
def index():
    return send_from_directory("web", "index.html")

@app.route("/api/generate", methods=["POST"])
def api_generate():
    try:
        patient = build_patient(request.get_json(force=True))
        tmp = tempfile.NamedTemporaryFile(suffix=".pdf", delete=False)
        tmp.close()
        generate_pdf(patient, tmp.name)
        safe = patient["name"].replace(" ","_")
        return send_file(tmp.name, mimetype="application/pdf",
                         as_attachment=True,
                         download_name=f"{patient['id']}_{safe}.pdf")
    except Exception:
        return jsonify({"error": traceback.format_exc()}), 500

@app.route("/api/phases")
def api_phases():
    return jsonify(list(PHASE_MAP.keys()))

if __name__ == "__main__":
    print("\n🌸  Cuidado Materno — servidor iniciado")
    print("   Acesse: http://localhost:5000\n")
    app.run(host="0.0.0.0", port=5000, debug=False)
