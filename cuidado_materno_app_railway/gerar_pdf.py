"""
gerar_pdf.py — Cuidado Materno  |  Isa Bonfiglioli
════════════════════════════════════════════════════
Uso:
    python gerar_pdf.py --xlsx Cuidado_Materno_Template.xlsx --id PAC001

O PDF é salvo em: ./pdfs/<ID>_<Nome>.pdf
"""

import argparse
import os
import io
import sys
from datetime import datetime

import openpyxl
from reportlab.pdfgen import canvas as rl_canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

# ── REGISTER UNICODE FONTS (suporte a acentos em português) ──────────────────
import platform, glob as _glob

def _find_font_dir():
    """Localiza as fontes DejaVu em Linux, Mac ou Windows."""
    candidates = [
        # Linux
        "/usr/share/fonts/truetype/dejavu",
        "/usr/share/fonts/dejavu",
        "/usr/share/fonts/truetype",
        # Mac — DejaVu via Homebrew ou instalação manual
        "/opt/homebrew/share/fonts",
        "/usr/local/share/fonts",
        os.path.expanduser("~/Library/Fonts"),
        "/Library/Fonts",
    ]
    for d in candidates:
        if os.path.exists(os.path.join(d, "DejaVuSans.ttf")):
            return d
    # Busca recursiva como último recurso
    for base in ["/usr/share/fonts", "/Library/Fonts", os.path.expanduser("~/Library/Fonts")]:
        for f in _glob.glob(f"{base}/**/DejaVuSans.ttf", recursive=True):
            return os.path.dirname(f)
    return None

_FONT_DIR = _find_font_dir()

if _FONT_DIR:
    pdfmetrics.registerFont(TTFont("DejaVu",            os.path.join(_FONT_DIR, "DejaVuSans.ttf")))
    pdfmetrics.registerFont(TTFont("DejaVu-Bold",       os.path.join(_FONT_DIR, "DejaVuSans-Bold.ttf")))
    pdfmetrics.registerFont(TTFont("DejaVu-Oblique",    os.path.join(_FONT_DIR, "DejaVuSans-Oblique.ttf")))
    pdfmetrics.registerFont(TTFont("DejaVu-BoldOblique",os.path.join(_FONT_DIR, "DejaVuSans-BoldOblique.ttf")))
else:
    # Fallback: baixa DejaVu automaticamente na pasta assets/
    import urllib.request, zipfile, io
    _ASSET_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "fonts")
    os.makedirs(_ASSET_DIR, exist_ok=True)
    _dejavu_zip = "https://github.com/dejavu-fonts/dejavu-fonts/releases/download/version_2_37/dejavu-fonts-ttf-2.37.zip"
    print("Baixando fontes DejaVu (primeira vez apenas)...")
    try:
        data = urllib.request.urlopen(_dejavu_zip, timeout=30).read()
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            for name in z.namelist():
                if name.endswith(".ttf") and "DejaVuSans" in name and "Math" not in name:
                    fname = os.path.basename(name)
                    with open(os.path.join(_ASSET_DIR, fname), "wb") as out:
                        out.write(z.read(name))
        _FONT_DIR = _ASSET_DIR
        pdfmetrics.registerFont(TTFont("DejaVu",            os.path.join(_FONT_DIR, "DejaVuSans.ttf")))
        pdfmetrics.registerFont(TTFont("DejaVu-Bold",       os.path.join(_FONT_DIR, "DejaVuSans-Bold.ttf")))
        pdfmetrics.registerFont(TTFont("DejaVu-Oblique",    os.path.join(_FONT_DIR, "DejaVuSans-Oblique.ttf")))
        pdfmetrics.registerFont(TTFont("DejaVu-BoldOblique",os.path.join(_FONT_DIR, "DejaVuSans-BoldOblique.ttf")))
        print("Fontes instaladas em:", _FONT_DIR)
    except Exception as _e:
        print(f"Aviso: não foi possível baixar as fontes ({_e}). Usando Helvetica como fallback.")
        for _alias, _base in [("DejaVu","Helvetica"),("DejaVu-Bold","Helvetica-Bold"),
                               ("DejaVu-Oblique","Helvetica-Oblique"),("DejaVu-BoldOblique","Helvetica-BoldOblique")]:
            from reportlab.lib.fonts import addMapping
            # map DejaVu aliases to built-in fonts
            pdfmetrics.registerFontFamily(_alias, normal=_base, bold=_base, italic=_base, boldItalic=_base)
from pypdf import PdfReader, PdfWriter

# ── PATHS ─────────────────────────────────────────────────────────────────────
SCRIPT_DIR   = os.path.dirname(os.path.abspath(__file__))
COVER_PDF    = os.path.join(SCRIPT_DIR, "assets", "capa_template.pdf")
LOGO_PNG     = os.path.join(SCRIPT_DIR, "assets", "logo_transparent.png")
OUTPUT_DIR   = os.path.join(SCRIPT_DIR, "pdfs")

# ── BRAND PALETTE ─────────────────────────────────────────────────────────────
WHITE       = colors.HexColor("#ffffff")
MAUVE       = colors.HexColor("#9b6e74")
PLUM        = colors.HexColor("#4b133a")
LINEN       = colors.HexColor("#cdbcb5")
BLACK       = colors.HexColor("#000000")
BURGUNDY    = colors.HexColor("#3d0f2c")
PLUM_LIGHT  = colors.HexColor("#7a3060")
MAUVE_LIGHT = colors.HexColor("#e8d8db")
LINEN_DARK  = colors.HexColor("#a89890")
LINEN_LIGHT = colors.HexColor("#f5f0ed")
CREAM_BG    = colors.HexColor("#faf7f5")

W, H = A4

# ── PHASE CONFIG ──────────────────────────────────────────────────────────────
PHASE_MAP = {
    "Pré Gestação":               (0, "Você está na fase pré-gestacional. Este é o momento ideal para otimizar sua alimentação, iniciar suplementação de ácido fólico e preparar seu corpo para a gestação."),
    "1º Trimestre":               (1, "Você está no 1º trimestre, entre as semanas 1 e 13. É a fase de maior vulnerabilidade do bebê e das náuseas. Ácido fólico, vitamina B6 e hidratação são prioridade."),
    "2º Trimestre":               (2, "Você está no 2º trimestre, entre as semanas 14 e 27. Os enjoos tendem a diminuir e o apetite aumenta. É a fase com maior risco de diabetes gestacional — o TOTG 75g deve ser solicitado entre 24 e 28 semanas."),
    "3º Trimestre":               (3, "Você está no 3º trimestre, entre as semanas 28 e 40. O bebê está em crescimento acelerado. Ferro, cálcio, ômega-3 e vitamina K são fundamentais. Prepare-se também para a amamentação."),
    "Puerpério e Amamentação":    (4, "Você está no puerpério e amamentação. Suas necessidades nutricionais continuam elevadas — especialmente cálcio, vitamina D, ferro e proteínas — para sustentar a produção de leite e sua recuperação."),
    "Emagrecimento Pós-Parto":    (5, "Você está na fase de emagrecimento pós-parto. O foco é recuperar o peso de forma saudável e gradual, preservando a massa muscular e garantindo nutrição adequada."),
}

CRITICAL_POINTS_MAP = {
    "Pré Gestação": [
        "Iniciar ácido fólico 400 mcg/dia pelo menos 3 meses antes da gestação",
        "Avaliar e corrigir deficiências nutricionais: ferro, vitamina D, B12",
        "Controlar peso corporal — IMC ideal melhora desfechos gestacionais",
        "Evitar álcool, tabaco e medicamentos sem orientação médica",
    ],
    "1º Trimestre": [
        "Ácido fólico 400–600 mcg/dia — fundamental para fechamento do tubo neural",
        "Controle das náuseas: fracionar refeições, preferir alimentos frios e secos",
        "Evitar alimentos de risco: crus, embutidos, queijos moles não pasteurizados",
        "Vitamina B6 pode auxiliar no controle das náuseas — verificar com médico",
    ],
    "2º Trimestre": [
        "Rastreamento de diabetes gestacional (TOTG 75g) entre 24 e 28 semanas",
        "Necessidade aumentada de ferro: risco de anemia ferropriva",
        "Vitamina D: deficiência muito comum — verificar dosagem sérica",
        "Ganho de peso deve ser monitorado: meta de +0,4 kg/semana (IMC normal)",
        "Consumo de ácido fólico deve continuar (400–600 mcg/dia)",
    ],
    "3º Trimestre": [
        "Ferro e vitamina C juntos potencializam a absorção — monitorar hemograma",
        "Cálcio 1.000 mg/dia — essencial para mineralização óssea do bebê",
        "Ômega-3 DHA 200 mg/dia — desenvolvimento cerebral e visual do bebê",
        "Monitorar pressão arterial — risco de pré-eclâmpsia aumenta nesta fase",
        "Preparar alimentação para amamentação: aumentar calorias e líquidos",
    ],
    "Puerpério e Amamentação": [
        "Calorias aumentadas: +500 kcal/dia durante amamentação exclusiva",
        "Vitamina D e cálcio continuam essenciais para mãe e bebê",
        "Hidratação adequada: pelo menos 2,5 L de água por dia",
        "Ferro: verificar hemograma pós-parto, repor se necessário",
    ],
    "Emagrecimento Pós-Parto": [
        "Déficit calórico moderado: máximo 500 kcal/dia abaixo do gasto",
        "Preservar proteína: mínimo 1,2–1,6 g/kg/dia para manter massa muscular",
        "Não iniciar dietas restritivas durante amamentação",
        "Exercício gradual: iniciar com caminhadas, fortalecer core progressivamente",
    ],
}

PHASES_LABELS = [
    ("Pré\nGestação",        "pré"),
    ("1º\nTrimestre",        "1t"),
    ("2º\nTrimestre",        "2t"),
    ("3º\nTrimestre",        "3t"),
    ("Puerpério\nAmamentação","purp"),
    ("Emagrecimento\nPós-Parto","emag"),
]

ALERT_STYLES = [
    {"color": PLUM,       "bg": MAUVE_LIGHT,                    "stripe": MAUVE},
    {"color": BURGUNDY,   "bg": colors.HexColor("#f0e4ec"),     "stripe": PLUM},
    {"color": PLUM_LIGHT, "bg": colors.HexColor("#ede4f0"),     "stripe": PLUM_LIGHT},
]


# ══════════════════════════════════════════════════════════════════════════════
# 1. READ EXCEL
# ══════════════════════════════════════════════════════════════════════════════

def read_patient(xlsx_path: str, patient_id: str) -> dict:
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)

    # ── Pacientes tab ─────────────────────────────────────────────────────────
    ws_pac = wb["👤 Pacientes"]
    patient_row = None
    for row in ws_pac.iter_rows(min_row=4, values_only=True):
        if str(row[0]).strip() == patient_id:
            patient_row = row
            break
    if not patient_row:
        sys.exit(f"❌  Paciente '{patient_id}' não encontrada na aba Pacientes.")

    pid, name, date, phase, weeks, age, plan_type, welcome_msg = patient_row[:8]

    # Derive first name
    first_name = str(name).split()[0] if name else ""

    # Phase index and description
    phase_str = str(phase).strip()
    phase_index, phase_desc = PHASE_MAP.get(phase_str, (0, ""))
    critical_points = CRITICAL_POINTS_MAP.get(phase_str, [])

    # ── Exames tab ────────────────────────────────────────────────────────────
    ws_ex = wb["🔬 Exames"]
    exams = []
    for row in ws_ex.iter_rows(min_row=4, values_only=True):
        if row[0] and str(row[0]).strip() == patient_id and row[1]:
            obs = str(row[2]).strip() if row[2] else ""
            label = str(row[1]).strip()
            if obs:
                label = f"{label}  ({obs})"
            exams.append((label, False))

    # ── Alertas tab ───────────────────────────────────────────────────────────
    ws_al = wb["⚠ Alertas"]
    alerts_raw = {}
    for row in ws_al.iter_rows(min_row=4, values_only=True):
        if row[0] and str(row[0]).strip() == patient_id and row[2]:
            num = int(row[1]) if row[1] else 99
            alerts_raw[num] = {"title": str(row[2]).strip(), "text": str(row[3]).strip() if row[3] else ""}

    alerts = []
    for num in sorted(alerts_raw.keys()):
        style = ALERT_STYLES[(num - 1) % len(ALERT_STYLES)]
        alerts.append({**alerts_raw[num], **style})

    # ── Plano tab ─────────────────────────────────────────────────────────────
    ws_pl = wb["💊 Plano"]
    supplements, food_adjustments, monitored_exams, steps_raw = [], [], [], {}

    for row in ws_pl.iter_rows(min_row=4, values_only=True):
        if not row[0] or str(row[0]).strip() != patient_id:
            continue
        cat   = str(row[1]).strip() if row[1] else ""
        ordem = int(row[2]) if row[2] else 99
        desc  = str(row[3]).strip() if row[3] else ""
        prazo = str(row[4]).strip() if row[4] else ""

        if cat == "Suplementação":
            supplements.append((ordem, desc))
        elif cat == "Alimentação":
            food_adjustments.append((ordem, desc))
        elif cat == "Exame Monitorar":
            monitored_exams.append((ordem, desc))
        elif cat == "Passo do Plano":
            steps_raw[ordem] = (prazo, desc)

    supplements     = [d for _, d in sorted(supplements)]
    food_adjustments= [d for _, d in sorted(food_adjustments)]
    monitored_exams = [d for _, d in sorted(monitored_exams)]
    steps           = [(p, d) for _, (p, d) in sorted(steps_raw.items())]

    # Plan type description
    plan_desc_map = {
        "Pontual":    "Consulta única com orientações para o momento atual.",
        "Trimestral": "Acompanhamento a cada 3 meses com monitoramento de exames entre as consultas.",
        "Semestral":  "Acompanhamento a cada 6 meses com avaliação nutricional completa.",
    }
    plan_desc = plan_desc_map.get(str(plan_type).strip(), "")

    return {
        "id":               str(pid).strip(),
        "name":             str(name).strip(),
        "first_name":       first_name,
        "age":              int(age) if age else 0,
        "phase":            phase_str,
        "phase_index":      phase_index,
        "weeks":            int(weeks) if weeks else 0,
        "date":             str(date).strip() if date else datetime.today().strftime("%d/%m/%Y"),
        "nutritionist":     "Isa Bonfiglioli",
        "welcome_msg":      str(welcome_msg).strip() if welcome_msg else "",
        "phase_description":phase_desc,
        "critical_points":  critical_points,
        "exams":            exams,
        "alerts":           alerts,
        "plan": {
            "type":             str(plan_type).strip(),
            "desc":             plan_desc,
            "supplements":      supplements,
            "food_adjustments": food_adjustments,
            "monitored_exams":  monitored_exams,
            "steps":            steps,
        },
    }


# ══════════════════════════════════════════════════════════════════════════════
# 2. PDF HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def wrap_text(c, text, font, size, max_w):
    """Wrap text to fit max_w. c can be None for estimation (uses char-based estimate)."""
    words = str(text).split()
    lines, ln = [], ""
    for w in words:
        test = (ln + " " + w).strip()
        if c is None:
            # estimate: ~6px per char at size 7.5-10
            width = len(test) * size * 0.52
        else:
            width = c.stringWidth(test, font, size)
        if width < max_w:
            ln = test
        else:
            if ln:
                lines.append(ln)
            ln = w
    if ln:
        lines.append(ln)
    return lines


def draw_chrome(c, p, page_num):
    c.setFillColor(CREAM_BG)
    c.rect(0, 0, W, H, fill=1, stroke=0)
    c.setFillColor(PLUM)
    c.rect(0, H - 14*mm, W, 14*mm, fill=1, stroke=0)
    c.setFillColor(WHITE)
    c.setFont("DejaVu-Bold", 8)
    c.drawString(15*mm, H - 9*mm, f"{p['name']}  ·  Mapa Nutricional")
    c.setFont("DejaVu", 8)
    c.drawRightString(W - 15*mm, H - 9*mm, p["nutritionist"])
    c.setFillColor(MAUVE)
    c.rect(0, 0, W, 9*mm, fill=1, stroke=0)
    c.setFillColor(WHITE)
    c.setFont("DejaVu", 8)
    c.drawCentredString(W/2, 3*mm, f"Página {page_num}")


def section_header(c, num_label, title, lm, rm, y):
    c.setFillColor(PLUM)
    c.roundRect(lm, y - 6*mm, 7*mm, 7*mm, 3, fill=1, stroke=0)
    c.setFillColor(WHITE)
    c.setFont("DejaVu-Bold", 9)
    c.drawCentredString(lm + 3.5*mm, y - 4.5*mm, num_label)
    c.setFillColor(PLUM)
    c.setFont("DejaVu-Bold", 17)
    c.drawString(lm + 10*mm, y - 5*mm, title)
    c.setStrokeColor(MAUVE)
    c.setLineWidth(1.5)
    c.line(lm, y - 8*mm, rm, y - 8*mm)


# ══════════════════════════════════════════════════════════════════════════════
# 3. PAGE BUILDERS
# ══════════════════════════════════════════════════════════════════════════════

def page_cover_overlay(p):
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    band_center_y, block_half_h = 98.0, 38.0
    bx = W - 18*mm
    by = band_center_y + block_half_h
    c.setFillColor(WHITE)
    c.setFont("DejaVu-Bold", 22)
    c.drawRightString(bx, by, p["name"])
    c.setStrokeColor(colors.HexColor("#E8D0D4"))
    c.setLineWidth(0.7)
    c.line(bx - 200, by - 8, bx, by - 8)
    c.setFillColor(colors.HexColor("#F0DADE"))
    c.setFont("DejaVu-Bold", 11)
    c.drawRightString(bx, by - 23, f"{p['phase']}  ·  {p['weeks']} semanas")
    c.setFillColor(colors.HexColor("#DDBEBC"))
    c.setFont("DejaVu", 9)
    age_str = f"{p['age']} anos  ·  " if p.get("age") else ""
    c.drawRightString(bx, by - 39, f"{age_str}Consulta: {p['date']}")
    c.setFillColor(colors.HexColor("#C9A4A6"))
    c.setFont("DejaVu", 8.5)
    c.drawRightString(bx, by - 54, f"Nutricionista: {p['nutritionist']}")
    c.save()
    buf.seek(0)
    return buf


def page_welcome(p):
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    c.setFillColor(CREAM_BG)
    c.rect(0, 0, W, H, fill=1, stroke=0)
    c.setFillColor(MAUVE_LIGHT)
    c.circle(-20, H + 20, 120, fill=1, stroke=0)
    c.setFillColor(colors.HexColor("#e8e0f0"))
    c.circle(W + 50, -50, 140, fill=1, stroke=0)
    c.setFillColor(PLUM)
    c.rect(0, H - 6*mm, W, 6*mm, fill=1, stroke=0)
    if os.path.exists(LOGO_PNG):
        lw = 26*mm
        try:
            c.drawImage(LOGO_PNG, W - lw - 14*mm, H - 6*mm - lw - 5*mm,
                        lw, lw, mask="auto", preserveAspectRatio=True)
        except Exception:
            pass
    lm, rm = 22*mm, W - 22*mm
    c.setFillColor(MAUVE)
    c.setFont("DejaVu-Bold", 38)
    c.drawString(lm, H - 46*mm, "Ola,")
    c.setFillColor(PLUM)
    c.setFont("DejaVu-Bold", 46)
    c.drawString(lm, H - 64*mm, p["first_name"] + "!")
    c.setStrokeColor(MAUVE)
    c.setLineWidth(1.5)
    c.line(lm, H - 70*mm, rm, H - 70*mm)
    bw = 86*mm
    c.setFillColor(MAUVE_LIGHT)
    c.roundRect(lm, H - 84*mm, bw, 9*mm, 4, fill=1, stroke=0)
    c.setFillColor(PLUM)
    c.setFont("DejaVu-Bold", 10)
    c.drawCentredString(lm + bw/2, H - 80.5*mm,
                        f"{p['phase']}  ·  {p['weeks']} semanas gestacionais")

    # Welcome message — from sheet or default
    welcome = p.get("welcome_msg") or (
        "Com base na nossa teleconsulta, preparei este guia "
        "pensado especialmente para voce e para esta fase tao especial da sua vida. "
        "Aqui voce encontra seu diagnostico nutricional, os exames importantes desta fase, "
        "alertas personalizados e o plano de cuidado que montamos juntas. "
        "Guarde este material com carinho — ele e seu!"
    )
    c.setFillColor(LINEN_DARK)
    c.setFont("DejaVu", 11.5)
    lines = wrap_text(c, welcome, "DejaVu", 11.5, rm - lm)
    ty = H - 97*mm
    for ln in lines:
        c.drawString(lm, ty, ln)
        ty -= 7.5*mm

    # Index
    idx_y = H - 172*mm
    c.setFillColor(PLUM)
    c.setFont("DejaVu-Bold", 15)
    c.drawString(lm, idx_y, "O que voce encontra neste material")
    c.setStrokeColor(MAUVE)
    c.setLineWidth(1.2)
    c.line(lm, idx_y - 5, rm, idx_y - 5)
    sections = [
        ("01", "Mapa\nNutricional",     PLUM,       MAUVE_LIGHT),
        ("02", "Checklist\nde Exames",  BURGUNDY,   colors.HexColor("#f0e4ec")),
        ("03", "Alertas\nNutricionais", PLUM_LIGHT, colors.HexColor("#ede4f0")),
        ("04", "Plano de\nCuidado",     MAUVE,      LINEN_LIGHT),
    ]
    n, gap = len(sections), 6*mm
    cw_card = (W - 44*mm - (n-1)*gap) / n
    ch = cw_card   # square cards
    cy = idx_y - 12*mm - ch
    for i, (num, title, col, bg) in enumerate(sections):
        cx = lm + i*(cw_card + gap)
        c.setFillColor(bg)
        c.roundRect(cx, cy, cw_card, ch, 5, fill=1, stroke=0)
        c.setFillColor(col)
        c.roundRect(cx, cy + ch - 16*mm, cw_card, 16*mm, 5, fill=1, stroke=0)
        c.rect(cx, cy + ch - 16*mm, cw_card, 8*mm, fill=1, stroke=0)
        c.setFillColor(WHITE)
        c.setFont("DejaVu-Bold", 18)
        c.drawCentredString(cx + cw_card/2, cy + ch - 11*mm, num)
        c.setFillColor(col)
        c.setFont("DejaVu-Bold", 10)
        for j, ln in enumerate(title.split("\n")):
            c.drawCentredString(cx + cw_card/2, cy + ch - 22*mm - j*12, ln)
    c.setFillColor(MAUVE)
    c.rect(0, 0, W, 9*mm, fill=1, stroke=0)
    c.setFillColor(WHITE)
    c.setFont("DejaVu", 8)
    c.drawCentredString(W/2, 3*mm, f"{p['name']}  ·  Mapa Nutricional Personalizado")
    c.save()
    buf.seek(0)
    return buf


def page_mapa(p):
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    draw_chrome(c, p, 3)
    lm, rm = 18*mm, W - 18*mm
    cw = rm - lm
    y = H - 22*mm
    section_header(c, "01", "Mapa Nutricional  —  Diagnostico", lm, rm, y)

    # Timeline
    tl_top = y - 14*mm
    n_ph = len(PHASES_LABELS)
    step = cw / n_ph
    cy_tl = tl_top - 28*mm
    cur = p["phase_index"]
    c.setStrokeColor(LINEN)
    c.setLineWidth(3)
    c.line(lm + step/2, cy_tl, rm - step/2, cy_tl)
    c.setStrokeColor(MAUVE)
    c.setLineWidth(3)
    c.line(lm + step/2, cy_tl, lm + step/2 + cur*step, cy_tl)
    for i, (label, _) in enumerate(PHASES_LABELS):
        cx_ph = lm + step/2 + i*step
        is_cur = i == cur
        is_past = i < cur
        r = 11 if is_cur else 8
        if is_cur:
            c.setFillColor(MAUVE_LIGHT)
            c.setStrokeColor(MAUVE_LIGHT)
            c.circle(cx_ph, cy_tl, r + 5, fill=1, stroke=0)
            c.setFillColor(PLUM)
            c.setStrokeColor(PLUM)
        elif is_past:
            c.setFillColor(MAUVE)
            c.setStrokeColor(MAUVE)
        else:
            c.setFillColor(WHITE)
            c.setStrokeColor(LINEN)
        c.setLineWidth(2)
        c.circle(cx_ph, cy_tl, r, fill=1, stroke=1)
        if is_past:
            c.setFillColor(WHITE)
            c.setFont("DejaVu-Bold", 8)
            # draw a simple tick mark instead of the letter 'v'
            c.setStrokeColor(WHITE)
            c.setLineWidth(1.5)
            r2 = 8
            c.line(cx_ph - 3.5, cy_tl - 1, cx_ph - 0.5, cy_tl - 4)
            c.line(cx_ph - 0.5, cy_tl - 4, cx_ph + 4, cy_tl + 2)
        if is_cur:
            c.setFillColor(PLUM)
            c.setFont("DejaVu-Bold", 7.5)
            c.drawCentredString(cx_ph, cy_tl + r + 11, "VOCE ESTA AQUI")
            path = c.beginPath()
            path.moveTo(cx_ph - 5, cy_tl + r + 9)
            path.lineTo(cx_ph + 5, cy_tl + r + 9)
            path.lineTo(cx_ph, cy_tl + r + 3)
            path.close()
            c.drawPath(path, fill=1, stroke=0)
        c.setFillColor(PLUM if is_cur else LINEN_DARK)
        c.setFont("DejaVu-Bold" if is_cur else "DejaVu", 7.5)
        for j, ln in enumerate(label.split("\n")):
            c.drawCentredString(cx_ph, cy_tl - r - 12 - j*10, ln)

    # Phase description box
    box_top = cy_tl - 38*mm
    box_h = 52*mm
    c.setFillColor(MAUVE_LIGHT)
    c.roundRect(lm, box_top - box_h, cw, box_h, 6, fill=1, stroke=0)
    c.setFillColor(MAUVE)
    c.roundRect(lm, box_top - box_h, 4, box_h, 2, fill=1, stroke=0)
    c.setFillColor(PLUM)
    c.setFont("DejaVu-Bold", 12)
    c.drawString(lm + 8*mm, box_top - 7*mm, f"Sobre o {p['phase']}")
    c.setFillColor(BLACK)
    c.setFont("DejaVu", 10.5)
    lines_desc = wrap_text(c, p["phase_description"], "DejaVu", 10.5, cw - 20*mm)
    ty = box_top - 16*mm
    for ln in lines_desc:
        c.drawString(lm + 8*mm, ty, ln)
        ty -= 6.5*mm

    # Critical points
    pc_top = box_top - box_h - 8*mm
    c.setFillColor(PLUM)
    c.setFont("DejaVu-Bold", 13)
    c.drawString(lm, pc_top, "Pontos Criticos desta Fase")
    c.setStrokeColor(MAUVE)
    c.setLineWidth(1)
    c.line(lm, pc_top - 4, rm, pc_top - 4)
    pt_y = pc_top - 12*mm
    for pt in p["critical_points"]:
        c.setFillColor(MAUVE)
        c.circle(lm + 3*mm, pt_y + 2, 3.5, fill=1, stroke=0)
        c.setFillColor(BLACK)
        c.setFont("DejaVu", 10.5)
        lns = wrap_text(c, pt, "DejaVu", 10.5, cw - 10*mm)
        c.drawString(lm + 8*mm, pt_y, lns[0])
        for extra in lns[1:]:
            pt_y -= 6*mm
            c.drawString(lm + 8*mm, pt_y, extra)
        pt_y -= 9*mm
    c.save()
    buf.seek(0)
    return buf


def page_checklist(p):
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    draw_chrome(c, p, 4)
    lm, rm = 18*mm, W - 18*mm
    cw = rm - lm
    y = H - 22*mm
    section_header(c, "02", "Checklist de Exames", lm, rm, y)

    exams = p["exams"]
    col_w = (cw - 6*mm) / 2
    row_h = 8*mm
    ex_top = y - 16*mm
    for ci in range(2):
        cx = lm + ci*(col_w + 6*mm)
        c.setFillColor(PLUM)
        c.roundRect(cx, ex_top - 7*mm, col_w, 7*mm, 3, fill=1, stroke=0)
        c.setFillColor(WHITE)
        c.setFont("DejaVu-Bold", 9)
        c.drawString(cx + 3*mm, ex_top - 5*mm, "Exame")
        c.drawRightString(cx + col_w - 3*mm, ex_top - 5*mm, "Realizado")
    half = (len(exams) + 1) // 2
    col1, col2 = exams[:half], exams[half:]
    for ci, col_exams in enumerate([col1, col2]):
        cx = lm + ci*(col_w + 6*mm)
        for ri, (name, done) in enumerate(col_exams):
            ey = ex_top - 7*mm - (ri+1)*row_h
            bg = LINEN_LIGHT if ri % 2 == 0 else WHITE
            c.setFillColor(bg)
            c.rect(cx, ey, col_w, row_h, fill=1, stroke=0)
            c.setFillColor(BLACK)
            c.setFont("DejaVu", 9)
            c.drawString(cx + 3*mm, ey + 2.5*mm, name)
            cbx, cby = cx + col_w - 10*mm, ey + 1.5*mm
            c.setFillColor(WHITE)
            c.setStrokeColor(MAUVE)
            c.setLineWidth(1)
            c.roundRect(cbx, cby, 5*mm, 5*mm, 2, fill=1, stroke=1)
        c.setStrokeColor(LINEN)
        c.setLineWidth(0.5)
        c.rect(cx, ex_top - 7*mm - (len(col_exams)+1)*row_h,
               col_w, (len(col_exams)+1)*row_h, fill=0, stroke=1)

    table_rows = max(len(col1), len(col2))
    mon_top = ex_top - 7*mm - (table_rows + 1)*row_h - 10*mm
    c.setFillColor(PLUM)
    c.setFont("DejaVu-Bold", 13)
    c.drawString(lm, mon_top, "Monitoramento de Peso e Pressao Arterial")
    c.setStrokeColor(MAUVE)
    c.setLineWidth(1)
    c.line(lm, mon_top - 4, rm, mon_top - 4)
    cols_mon = ["Periodo", "Data", "Peso (kg)", "Pressao Arterial", "Obs."]
    col_widths = [35*mm, 28*mm, 28*mm, 42*mm, cw - 133*mm]
    rh = 8*mm
    th_y = mon_top - 10*mm
    cx = lm
    for hdr_txt, cw_ in zip(cols_mon, col_widths):
        c.setFillColor(BURGUNDY)
        c.rect(cx, th_y, cw_, rh, fill=1, stroke=0)
        c.setFillColor(WHITE)
        c.setFont("DejaVu-Bold", 8.5)
        c.drawCentredString(cx + cw_/2, th_y + 2.5*mm, hdr_txt)
        cx += cw_
    for row in range(1, 11):
        ry = th_y - row*rh
        cx = lm
        bg = LINEN_LIGHT if row % 2 == 1 else WHITE
        for cw_ in col_widths:
            c.setFillColor(bg)
            c.rect(cx, ry, cw_, rh, fill=1, stroke=0)
            cx += cw_
        c.setFillColor(PLUM)
        c.setFont("DejaVu", 9)
        c.drawString(lm + 3*mm, ry + 2.5*mm, f"Quinzena {row}")
    c.setStrokeColor(LINEN)
    c.setLineWidth(0.5)
    c.rect(lm, th_y - 10*rh, cw, 11*rh, fill=0, stroke=1)
    c.save()
    buf.seek(0)
    return buf


def page_alertas(p):
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    draw_chrome(c, p, 5)
    lm, rm = 18*mm, W - 18*mm
    cw = rm - lm
    y = H - 22*mm
    section_header(c, "03", "Alertas de Riscos Nutricionais", lm, rm, y)
    ay = y - 18*mm
    for alert in p["alerts"]:
        lns = wrap_text(c, alert["text"], "DejaVu", 10, cw - 24*mm)
        # Title — wrap if too long
        c.setFillColor(alert["color"])
        c.setFont("DejaVu-Bold", 11)
        title_max_w = cw - 28*mm
        title_lns = wrap_text(c, alert["title"], "DejaVu-Bold", 11, title_max_w)
        title_h = len(title_lns) * 6*mm
        # Recalculate box_h including wrapped title
        box_h = 6*mm + title_h + len(lns)*6.5*mm + 6*mm
        c.setFillColor(alert["bg"])
        c.roundRect(lm, ay - box_h, cw, box_h, 6, fill=1, stroke=0)
        c.setFillColor(alert["stripe"])
        c.roundRect(lm, ay - box_h, 5, box_h, 2, fill=1, stroke=0)
        c.setFillColor(alert["color"])
        c.circle(lm + 13*mm, ay - 7.5*mm, 6, fill=1, stroke=0)
        c.setFillColor(WHITE)
        c.setFont("DejaVu-Bold", 8)
        c.drawCentredString(lm + 13*mm, ay - 9.5*mm, "!")
        c.setFillColor(alert["color"])
        c.setFont("DejaVu-Bold", 11)
        tty = ay - 8*mm
        for tln in title_lns:
            c.drawString(lm + 22*mm, tty, tln)
            tty -= 6*mm
        c.setFillColor(BLACK)
        c.setFont("DejaVu", 10)
        ty = tty - 2*mm
        for ln in lns:
            c.drawString(lm + 8*mm, ty, ln)
            ty -= 6.5*mm
        ay -= box_h + 8*mm
    c.save()
    buf.seek(0)
    return buf


def page_plano(p):
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)
    draw_chrome(c, p, 6)
    lm, rm = 18*mm, W - 18*mm
    cw = rm - lm
    y = H - 22*mm
    section_header(c, "04", "Planejamento do Cuidado", lm, rm, y)
    plan = p["plan"]

    # Plan type badge — height adapts to description text
    py = y - 18*mm
    c.setFont("DejaVu", 10)
    desc_lns = wrap_text(c, plan["desc"], "DejaVu", 10, cw - 38*mm)
    line_h   = 5.5*mm
    badge_h  = max(9*mm, len(desc_lns) * line_h + 4*mm)

    # Draw badge
    c.setFillColor(PLUM)
    c.roundRect(lm, py - badge_h, 32*mm, badge_h, 4, fill=1, stroke=0)
    c.setFillColor(WHITE)
    c.setFont("DejaVu-Bold", 11)
    c.drawCentredString(lm + 16*mm, py - badge_h/2 - 2, plan["type"])

    # Description — top-aligned with badge top, vertically centred
    total_text_h = len(desc_lns) * line_h
    c.setFillColor(BLACK)
    c.setFont("DejaVu", 10)
    desc_y = py - (badge_h - total_text_h) / 2 - line_h * 0.3
    for dl in desc_lns:
        c.drawString(lm + 35*mm, desc_y, dl)
        desc_y -= line_h

    # Two-column mini boxes — positioned below the badge
    col_y = py - badge_h - 4*mm
    half_w = (cw - 6*mm) / 2
    box_h = 82*mm

    def mini_box(cx, items, title, col, bg):
        c.setFillColor(bg)
        c.roundRect(cx, col_y - box_h, half_w, box_h, 5, fill=1, stroke=0)
        c.setFillColor(col)
        c.roundRect(cx, col_y - box_h, 4, box_h, 2, fill=1, stroke=0)
        c.setFillColor(col)
        c.setFont("DejaVu-Bold", 11)
        c.drawString(cx + 7*mm, col_y - 7*mm, title)
        c.setFillColor(BLACK)
        c.setFont("DejaVu", 9)
        iy = col_y - 14*mm
        for item in items:
            c.setFillColor(col)
            c.circle(cx + 9*mm, iy + 2, 2.5, fill=1, stroke=0)
            c.setFillColor(BLACK)
            lns = wrap_text(c, item, "DejaVu", 9, half_w - 16*mm)
            c.drawString(cx + 13*mm, iy, lns[0])
            for extra in lns[1:]:
                iy -= 5.5*mm
                c.drawString(cx + 13*mm, iy, extra)
            iy -= 7.5*mm

    mini_box(lm,                  plan["supplements"],     "Suplementacao",    PLUM,    MAUVE_LIGHT)
    mini_box(lm + half_w + 6*mm,  plan["food_adjustments"],"Ajustes Alimentares", BURGUNDY, colors.HexColor("#f0e4ec"))

    # Monitored exams
    mon_y = col_y - box_h - 8*mm
    c.setFillColor(PLUM)
    c.setFont("DejaVu-Bold", 12)
    c.drawString(lm, mon_y, "Exames a Monitorar Nesta Fase")
    c.setStrokeColor(MAUVE)
    c.setLineWidth(1)
    c.line(lm, mon_y - 4, rm, mon_y - 4)
    ey = mon_y - 10*mm
    for ex in plan["monitored_exams"]:
        c.setFillColor(PLUM)
        c.circle(lm + 3*mm, ey + 2, 3, fill=1, stroke=0)
        c.setFillColor(BLACK)
        c.setFont("DejaVu", 10.5)
        c.drawString(lm + 8*mm, ey - 1, ex)
        ey -= 8*mm

    # Steps
    st_y = ey - 6*mm
    c.setFillColor(PLUM)
    c.setFont("DejaVu-Bold", 12)
    c.drawString(lm, st_y, "Passo a Passo do Plano")
    c.setStrokeColor(MAUVE)
    c.setLineWidth(1)
    c.line(lm, st_y - 4, rm, st_y - 4)
    steps = plan["steps"]
    n_st = len(steps)
    if n_st:
        sw = (cw - (n_st-1)*4*mm) / n_st
        sh_num = 10*mm
        # dynamically size body height to fit all text
        def calc_body_h(label, text, sw):
            lns = wrap_text(None, text, "DejaVu", 8, sw - 6*mm)
            return max(30*mm, 10*mm + len(lns)*5.5*mm + 4*mm)
        # pre-compute max body height across all steps
        sh_body = max(calc_body_h(lbl, txt, sw) for lbl, txt in steps)
        for i, (label, text) in enumerate(steps):
            sx = lm + i*(sw + 4*mm)
            sy_num = st_y - 10*mm - sh_num
            c.setFillColor(PLUM)
            c.roundRect(sx, sy_num, sw, sh_num, 3, fill=1, stroke=0)
            c.setFillColor(WHITE)
            c.setFont("DejaVu-Bold", 12)
            c.drawCentredString(sx + sw/2, sy_num + 2.5*mm, str(i+1))
            c.setFillColor(MAUVE_LIGHT)
            c.roundRect(sx, sy_num - sh_body, sw, sh_body, 3, fill=1, stroke=0)
            c.setFillColor(PLUM)
            c.setFont("DejaVu-Bold", 7.5)
            # wrap label too
            lbl_lns = wrap_text(c, label, "DejaVu-Bold", 7.5, sw - 4*mm)
            lbl_y = sy_num - 6*mm
            for ll in lbl_lns:
                c.drawCentredString(sx + sw/2, lbl_y, ll)
                lbl_y -= 5*mm
            c.setFillColor(BLACK)
            c.setFont("DejaVu", 7.5)
            lns = wrap_text(c, text, "DejaVu", 7.5, sw - 6*mm)
            ty = lbl_y - 2*mm
            for ln in lns:
                c.drawCentredString(sx + sw/2, ty, ln)
                ty -= 5.5*mm
        note_y = st_y - 10*mm - sh_num - sh_body - 8*mm
    else:
        note_y = st_y - 20*mm

    # Footer note
    c.setFillColor(MAUVE_LIGHT)
    c.roundRect(lm, note_y - 8*mm, cw, 10*mm, 4, fill=1, stroke=0)
    c.setFillColor(LINEN_DARK)
    c.setFont("DejaVu", 8)
    c.drawCentredString(W/2, note_y - 3.5*mm,
                        "Este material e personalizado e elaborado com base na sua teleconsulta. "
                        "Nao substitui o acompanhamento medico.")
    c.save()
    buf.seek(0)
    return buf


# ══════════════════════════════════════════════════════════════════════════════
# 4. ASSEMBLE
# ══════════════════════════════════════════════════════════════════════════════

def page_back_cover(p):
    """Back cover — identical to front cover template with 'Obrigada' instead of patient name."""
    buf = io.BytesIO()
    c = rl_canvas.Canvas(buf, pagesize=A4)

    band_center_y = 98.0
    block_half_h  = 28.0
    bx = W - 18*mm
    by = band_center_y + block_half_h

    # "Obrigada" — large, white, bold (same style as patient name)
    c.setFillColor(WHITE)
    c.setFont("DejaVu-Bold", 28)
    c.drawRightString(bx, by, "Obrigada")

    # Thin divider
    c.setStrokeColor(colors.HexColor("#E8D0D4"))
    c.setLineWidth(0.7)
    c.line(bx - 160, by - 8, bx, by - 8)

    # Date
    c.setFillColor(colors.HexColor("#F0DADE"))
    c.setFont("DejaVu", 10)
    c.drawRightString(bx, by - 24, f"Consulta: {p['date']}")

    # Nutritionist
    c.setFillColor(colors.HexColor("#DDBEBC"))
    c.setFont("DejaVu", 9)
    c.drawRightString(bx, by - 40, p["nutritionist"])

    c.save()
    buf.seek(0)
    return buf


def generate_pdf(patient: dict, output_path: str):
    writer = PdfWriter()

    # Page 1 — cover template + overlay
    overlay_buf = page_cover_overlay(patient)
    if os.path.exists(COVER_PDF):
        cover_page = PdfReader(COVER_PDF).pages[0]
        cover_page.merge_page(PdfReader(overlay_buf).pages[0])
        writer.add_page(cover_page)
    else:
        # fallback: overlay only
        writer.add_page(PdfReader(overlay_buf).pages[0])
        print(f"⚠  Capa template não encontrada em {COVER_PDF} — usando overlay apenas.")

    # Pages 2–6
    for builder in [page_welcome, page_mapa, page_checklist, page_alertas, page_plano]:
        writer.add_page(PdfReader(builder(patient)).pages[0])

    # Back cover
    back_overlay_buf = page_back_cover(patient)
    if os.path.exists(COVER_PDF):
        back_cover_page = PdfReader(COVER_PDF).pages[0]
        back_cover_page.merge_page(PdfReader(back_overlay_buf).pages[0])
        writer.add_page(back_cover_page)
    else:
        writer.add_page(PdfReader(back_overlay_buf).pages[0])

    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    with open(output_path, "wb") as f:
        writer.write(f)

    print(f"✅  PDF gerado: {output_path}  ({len(writer.pages)} páginas)")


# ══════════════════════════════════════════════════════════════════════════════
# 5. CLI ENTRY POINT
# ══════════════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(
        description="Gera o Mapa Nutricional Personalizado a partir do Google Sheets (.xlsx)")
    parser.add_argument("--xlsx", required=True,
                        help="Caminho para o arquivo Cuidado_Materno_Template.xlsx")
    parser.add_argument("--id",   required=True,
                        help="ID da paciente (ex: PAC001)")
    parser.add_argument("--out",  default=None,
                        help="Caminho de saída do PDF (opcional)")
    args = parser.parse_args()

    print(f"📋  Lendo dados de: {args.xlsx}")
    patient = read_patient(args.xlsx, args.id)
    print(f"👤  Paciente: {patient['name']}  |  {patient['phase']}  |  {patient['weeks']} sem")

    safe_name = patient["name"].replace(" ", "_")
    out_path = args.out or os.path.join(OUTPUT_DIR, f"{args.id}_{safe_name}.pdf")

    generate_pdf(patient, out_path)


if __name__ == "__main__":
    main()
