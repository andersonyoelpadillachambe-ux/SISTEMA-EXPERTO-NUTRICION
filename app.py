import streamlit as st
import pandas as pd
from datetime import date
import streamlit.components.v1 as components

EXCEL_PATH = 'base_nutricional.xlsx'

# ── CÁLCULOS ─────────────────────────────────────────────────────────────────

def calcular_imc(peso, altura_m):
    return round(peso / (altura_m ** 2), 2)

def clasificar_imc(imc):
    if imc < 18.5:
        return "Bajo peso", "#e74c3c"
    elif imc < 25:
        return "Normal", "#27ae60"
    elif imc < 30:
        return "Sobrepeso", "#f39c12"
    elif imc < 35:
        return "Obesidad Grado I", "#e74c3c"
    elif imc < 40:
        return "Obesidad Grado II", "#c0392b"
    else:
        return "Obesidad Grado III", "#922b21"

def calcular_tmb(peso, altura_cm, edad, sexo):
    if sexo == "m":
        return 10 * peso + 6.25 * altura_cm - 5 * edad + 5
    else:
        return 10 * peso + 6.25 * altura_cm - 5 * edad - 161

def factor_actividad(nivel):
    return {"1": 1.2, "2": 1.375, "3": 1.55, "4": 1.725, "5": 1.9}[nivel]

def calcular_get(tmb, factor):
    return tmb * factor

def ajuste_calorico(get, objetivo, imc):
    if objetivo == "1":
        deficit = min(500, get * 0.25)
        return round(get - deficit), f"Déficit de {round(deficit)} kcal"
    elif objetivo == "3":
        superavit = 400 if imc < 25 else 300
        return round(get + superavit), f"Superávit de {superavit} kcal"
    else:
        return round(get), "Sin ajuste — mantenimiento"

def distribuir_macros(calorias, objetivo):
    if objetivo == "1":
        pp, cp, fp = 0.35, 0.35, 0.30
    elif objetivo == "3":
        pp, cp, fp = 0.30, 0.45, 0.25
    else:
        pp, cp, fp = 0.25, 0.50, 0.25
    return round((calorias*pp)/4), round((calorias*cp)/4), round((calorias*fp)/9), pp, cp, fp

@st.cache_data
def cargar_alimentos(preferencia):
    try:
        df = pd.read_excel(EXCEL_PATH, sheet_name="Alimentos", header=3, skiprows=[4])
        df.columns = ["alimento","proteinas","carbos","grasas","calorias","fibra","tipo","grupo"]
        df = df.dropna(subset=["alimento"])
        df = df[df["alimento"].str.strip() != ""]
        df["alimento"] = df["alimento"].str.lower()
        for col in ["proteinas","carbos","grasas","calorias","fibra"]:
            df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    except Exception as e:
        st.error(f"Error cargando Excel: {e}")
        return pd.DataFrame()
    if preferencia == "2":
        df = df[~df["grupo"].isin(["Carnes","Pescados"])]
    elif preferencia == "3":
        df = df[~df["grupo"].isin(["Carnes","Pescados","Lácteos","Huevos"])]
    elif preferencia == "4":
        df = df[~df["alimento"].str.contains("pan|pasta|avena", case=False, na=False)]
    elif preferencia == "5":
        df = df[~df["grupo"].isin(["Embutidos"])]
    elif preferencia == "6":
        df = df[df["carbos"] < 20]
    return df

@st.cache_data
def get_all_base_ingredients_for_widget():
    try:
        df = pd.read_excel(EXCEL_PATH, sheet_name="Alimentos", header=3, skiprows=[4])
        df.columns = ["alimento","proteinas","carbos","grasas","calorias","fibra","tipo","grupo"]
        df = df.dropna(subset=["alimento"])
        df = df[df["alimento"].str.strip() != ""]
        df["alimento"] = df["alimento"].str.lower()
        return sorted(df["alimento"].unique().tolist())
    except:
        return []

def seleccionar_alimento(df_total, tipo, excluir=None, user_df=None, tracker=None):
    if excluir is None: excluir = []
    user_names = user_df["alimento"].tolist() if user_df is not None and not user_df.empty else []
    subset = df_total[df_total["tipo"] == tipo]
    subset = subset[~subset["alimento"].isin(excluir)]
    user_opts = subset[subset["alimento"].isin(user_names)]
    if not user_opts.empty:
        return user_opts.sample(1).iloc[0], False
    if not subset.empty:
        food = subset.sample(1).iloc[0]
        if tracker is not None and food["alimento"] not in tracker:
            tracker.append(food["alimento"])
        return food, True
    return None, False

def construir_comida(df, cal_obj, nombre, usados=None, user_df=None, tracker=None):
    if usados is None: usados = []
    if tracker is None: tracker = []
    comida, cal = [], 0
    prot, _ = seleccionar_alimento(df, "Proteína", usados, user_df, tracker)
    if prot is not None:
        p = max(80, min(round(cal_obj*0.4/(prot["calorias"]/100)), 300))
        c = round(prot["calorias"]*p/100)
        comida.append({"alimento": prot["alimento"].capitalize(), "porcion_g": p, "calorias": c,
                       "proteinas": round(prot["proteinas"]*p/100,1), "carbos": round(prot["carbos"]*p/100,1), "grasas": round(prot["grasas"]*p/100,1)})
        cal += c; usados.append(prot["alimento"])
    carb, _ = seleccionar_alimento(df, "Carbohidrato", usados, user_df, tracker)
    if carb is not None:
        p = max(50, min(round(cal_obj*0.35/(carb["calorias"]/100)), 250))
        c = round(carb["calorias"]*p/100)
        comida.append({"alimento": carb["alimento"].capitalize(), "porcion_g": p, "calorias": c,
                       "proteinas": round(carb["proteinas"]*p/100,1), "carbos": round(carb["carbos"]*p/100,1), "grasas": round(carb["grasas"]*p/100,1)})
        cal += c; usados.append(carb["alimento"])
    veg, _ = seleccionar_alimento(df, "Vegetal", usados, user_df, tracker)
    if veg is not None:
        p = 100; c = round(veg["calorias"]*p/100)
        comida.append({"alimento": veg["alimento"].capitalize(), "porcion_g": p, "calorias": c,
                       "proteinas": round(veg["proteinas"]*p/100,1), "carbos": round(veg["carbos"]*p/100,1), "grasas": round(veg["grasas"]*p/100,1)})
        cal += c; usados.append(veg["alimento"])
    if nombre.lower() in ["almuerzo","cena","colación tarde"]:
        grasa, _ = seleccionar_alimento(df, "Grasa", usados, user_df, tracker)
        if grasa is not None:
            p = 20; c = round(grasa["calorias"]*p/100)
            comida.append({"alimento": grasa["alimento"].capitalize(), "porcion_g": p, "calorias": c,
                           "proteinas": round(grasa["proteinas"]*p/100,1), "carbos": round(grasa["carbos"]*p/100,1), "grasas": round(grasa["grasas"]*p/100,1)})
            cal += c
    return comida, cal, usados

def nombres_comidas(n):
    return {2:["Desayuno","Cena"],3:["Desayuno","Almuerzo","Cena"],
            4:["Desayuno","Almuerzo","Colación tarde","Cena"],
            5:["Desayuno","Colación mañana","Almuerzo","Colación tarde","Cena"],
            6:["Desayuno","Colación mañana","Almuerzo","Colación tarde","Cena","Snack nocturno"]}.get(n,["Desayuno","Almuerzo","Cena"])

def generar_dieta(df, cal_obj, n, user_df=None):
    nombres = nombres_comidas(n)
    dist = {2:[0.45,0.55],3:[0.25,0.40,0.35],4:[0.25,0.35,0.15,0.25],
            5:[0.20,0.10,0.35,0.10,0.25],6:[0.20,0.10,0.30,0.10,0.25,0.05]}.get(n,[1/n]*n)
    dieta, usados, tracker = [], [], []
    for nombre, pct in zip(nombres, dist):
        items, cal_real, usados = construir_comida(df, round(cal_obj*pct), nombre, usados, user_df, tracker)
        dieta.append({"nombre": nombre, "cal_objetivo": round(cal_obj*pct), "cal_real": cal_real, "items": items})
    return dieta, list(set(tracker))

# ── HTML DEL REPORTE ──────────────────────────────────────────────────────────

def build_report_html(datos, imc, clasif_imc, color_imc, tmb, get,
                      cal_obj, ajuste_txt, prot_g, carb_g, gras_g,
                      pp, cp, fp, dieta, suggested_foods):

    def get_icon(nombre):
        n = nombre.lower()
        if "desayuno" in n: return "&#9788;"
        if "almuerzo" in n: return "&#9674;"
        if "cena" in n: return "&#9790;"
        if "colaci" in n: return "&#9671;"
        if "snack" in n: return "&#9670;"
        return "&#9675;"

    meals_html = ""
    total_cal = 0
    for i, comida in enumerate(dieta):
        icon = get_icon(comida["nombre"])
        rows = ""
        for item in comida["items"]:
            rows += f"""
            <tr>
                <td class="food-name">{item['alimento']}</td>
                <td class="food-val">{item['porcion_g']}g</td>
                <td class="food-val">{item['calorias']}</td>
                <td class="food-val">{item['proteinas']}</td>
                <td class="food-val">{item['carbos']}</td>
                <td class="food-val">{item['grasas']}</td>
            </tr>"""
        total_cal += comida["cal_real"]
        delay = i * 0.08
        meals_html += f"""
        <div class="meal-block" style="animation-delay:{delay}s">
            <div class="meal-header">
                <span class="meal-icon">{icon}</span>
                <span class="meal-name">{comida['nombre']}</span>
                <span class="meal-kcal">{comida['cal_objetivo']} kcal</span>
            </div>
            <table class="food-table">
                <thead>
                    <tr>
                        <th>Alimento</th><th>Porción</th><th>kcal</th>
                        <th>Prot.</th><th>Carbs.</th><th>Grasas</th>
                    </tr>
                </thead>
                <tbody>{rows}</tbody>
                <tfoot>
                    <tr>
                        <td colspan="2" class="subtotal-label">Subtotal</td>
                        <td colspan="4" class="subtotal-val">{comida['cal_real']} kcal</td>
                    </tr>
                </tfoot>
            </table>
        </div>
        {"<div class='meal-divider'></div>" if i < len(dieta)-1 else ""}"""

    dif = total_cal - cal_obj
    dif_color = "#27ae60" if abs(dif) < 150 else "#e74c3c"
    dif_label = "Dentro del objetivo" if abs(dif) < 150 else f"{'+'if dif>0 else ''}{dif} kcal de diferencia"

    shop_html = ""
    if suggested_foods:
        items_shop = "".join([f'<span class="shop-tag">{f.capitalize()}</span>' for f in sorted(set(suggested_foods))])
        shop_html = f"""
        <div class="section" style="animation-delay:0.4s">
            <div class="section-label">Lista de compras sugerida</div>
            <div class="shop-tags">{items_shop}</div>
        </div>"""

    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<link href="https://fonts.googleapis.com/css2?family=DM+Serif+Display:ital@0;1&family=DM+Sans:opsz,wght@9..40,300;9..40,400;9..40,500;9..40,600&display=swap" rel="stylesheet">
<style>
  *, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
  :root {{
    --bg: #f7f6f3;
    --surface: #ffffff;
    --border: #e8e5df;
    --text: #1a1a18;
    --muted: #6b6860;
    --accent: #2d5a27;
    --accent-light: #eef4ed;
    --gold: #8a6a00;
    --gold-light: #fdf8ec;
    --shadow: 0 1px 3px rgba(0,0,0,0.06), 0 4px 16px rgba(0,0,0,0.04);
  }}
  body {{
    font-family: 'DM Sans', sans-serif;
    background: var(--bg);
    color: var(--text);
    padding: 28px 20px 40px;
    line-height: 1.6;
    font-size: 14px;
  }}
  .report-header {{
    display: flex;
    justify-content: space-between;
    align-items: flex-end;
    border-bottom: 2px solid var(--text);
    padding-bottom: 18px;
    margin-bottom: 28px;
  }}
  .report-title {{
    font-family: 'DM Serif Display', serif;
    font-size: 2rem;
    color: var(--text);
    line-height: 1.1;
  }}
  .report-title em {{ font-style: italic; color: var(--accent); }}
  .report-meta {{
    text-align: right;
    font-size: 0.72rem;
    color: var(--muted);
    font-weight: 300;
    letter-spacing: 0.5px;
    text-transform: uppercase;
  }}
  .report-meta strong {{
    display: block;
    font-family: 'DM Serif Display', serif;
    font-size: 1rem;
    color: var(--text);
    text-transform: none;
    letter-spacing: 0;
    font-weight: 400;
    margin-bottom: 2px;
  }}
  .top-grid {{
    display: grid;
    grid-template-columns: 1fr 1fr 1fr;
    gap: 12px;
    margin-bottom: 12px;
  }}
  .energy-row {{
    display: grid;
    grid-template-columns: 1fr 1fr 1fr;
    gap: 12px;
    margin-bottom: 12px;
  }}
  .stat-card {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 18px 20px;
    box-shadow: var(--shadow);
    animation: fadeUp 0.5s ease both;
  }}
  .stat-card.dark {{
    background: #1a1a18;
    border-color: #1a1a18;
  }}
  .stat-card.dark .stat-label {{ color: rgba(255,255,255,0.5); }}
  .stat-card.dark .stat-value {{ color: #fff; }}
  .stat-card.dark .stat-sub {{ color: rgba(255,255,255,0.45); }}
  .stat-label {{
    font-size: 0.65rem;
    text-transform: uppercase;
    letter-spacing: 1px;
    color: var(--muted);
    font-weight: 500;
    margin-bottom: 6px;
  }}
  .stat-value {{
    font-family: 'DM Serif Display', serif;
    font-size: 1.9rem;
    color: var(--text);
    line-height: 1;
    margin-bottom: 4px;
  }}
  .stat-value small {{
    font-size: 0.85rem;
    font-family: 'DM Sans', sans-serif;
    font-weight: 300;
  }}
  .stat-sub {{ font-size: 0.72rem; color: var(--muted); }}
  .imc-badge {{
    display: inline-block;
    padding: 2px 10px;
    border-radius: 20px;
    font-size: 0.7rem;
    font-weight: 600;
    margin-top: 5px;
    background: {color_imc}18;
    color: {color_imc};
    border: 1px solid {color_imc}33;
  }}
  .macros-card {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 20px 22px;
    box-shadow: var(--shadow);
    margin-bottom: 12px;
    animation: fadeUp 0.5s ease both;
    animation-delay: 0.18s;
  }}
  .section-label {{
    font-size: 0.65rem;
    text-transform: uppercase;
    letter-spacing: 1px;
    color: var(--muted);
    font-weight: 500;
    margin-bottom: 16px;
    padding-bottom: 10px;
    border-bottom: 1px solid var(--border);
  }}
  .macros-grid {{ display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 20px; }}
  .macro-name {{ font-size: 0.68rem; text-transform: uppercase; letter-spacing: 0.8px; color: var(--muted); margin-bottom: 5px; font-weight: 500; }}
  .macro-val {{ font-family: 'DM Serif Display', serif; font-size: 1.5rem; color: var(--text); line-height: 1; margin-bottom: 8px; }}
  .macro-val small {{ font-size: 0.8rem; font-family: 'DM Sans', sans-serif; }}
  .macro-track {{ height: 3px; background: var(--border); border-radius: 4px; overflow: hidden; }}
  .macro-fill {{ height: 100%; border-radius: 4px; }}
  .fill-prot {{ background: #2d5a27; }}
  .fill-carb {{ background: #8a6a00; }}
  .fill-fat  {{ background: #1a3a5c; }}
  .macro-pct {{ font-size: 0.68rem; color: var(--muted); margin-top: 5px; }}
  .section {{
    background: var(--surface);
    border: 1px solid var(--border);
    border-radius: 10px;
    padding: 20px 22px;
    box-shadow: var(--shadow);
    margin-bottom: 12px;
    animation: fadeUp 0.5s ease both;
  }}
  .meal-block {{ margin-bottom: 20px; }}
  .meal-block:last-child {{ margin-bottom: 0; }}
  .meal-header {{
    display: flex;
    align-items: center;
    gap: 10px;
    margin-bottom: 10px;
  }}
  .meal-icon {{
    width: 28px; height: 28px;
    background: var(--accent-light);
    color: var(--accent);
    border-radius: 7px;
    display: inline-flex;
    align-items: center;
    justify-content: center;
    font-size: 0.9rem;
    flex-shrink: 0;
  }}
  .meal-name {{
    font-family: 'DM Serif Display', serif;
    font-size: 1.05rem;
    color: var(--text);
    flex: 1;
  }}
  .meal-kcal {{
    font-size: 0.72rem;
    color: var(--muted);
    background: var(--bg);
    padding: 2px 10px;
    border-radius: 20px;
    border: 1px solid var(--border);
    font-weight: 500;
  }}
  .food-table {{ width: 100%; border-collapse: collapse; font-size: 0.8rem; }}
  .food-table thead tr {{ background: var(--bg); }}
  .food-table th {{
    text-align: left; padding: 7px 10px;
    font-size: 0.63rem; text-transform: uppercase;
    letter-spacing: 0.8px; color: var(--muted);
    font-weight: 500; border-bottom: 1px solid var(--border);
  }}
  .food-table th:not(:first-child) {{ text-align: center; }}
  .food-name {{ padding: 9px 10px; color: var(--text); font-weight: 500; border-bottom: 1px solid var(--border); }}
  .food-val {{ padding: 9px 10px; color: var(--muted); text-align: center; border-bottom: 1px solid var(--border); font-variant-numeric: tabular-nums; }}
  .subtotal-label {{ padding: 8px 10px; font-size: 0.68rem; text-transform: uppercase; letter-spacing: 0.8px; color: var(--muted); font-weight: 600; }}
  .subtotal-val {{ padding: 8px 10px; font-weight: 700; color: var(--accent); font-size: 0.85rem; }}
  .meal-divider {{ height: 1px; background: var(--border); margin: 16px 0; }}
  .summary-row {{
    display: flex; justify-content: space-between; align-items: center;
    padding: 11px 0; border-bottom: 1px solid var(--border); font-size: 0.85rem;
  }}
  .summary-row:last-child {{ border-bottom: none; }}
  .summary-key {{ color: var(--muted); }}
  .summary-val {{ font-weight: 600; }}
  .shop-tags {{ display: flex; flex-wrap: wrap; gap: 7px; }}
  .shop-tag {{
    background: var(--gold-light); color: var(--gold);
    border: 1px solid #e8d48033; padding: 4px 12px;
    border-radius: 20px; font-size: 0.76rem; font-weight: 500;
  }}
  .rec-list {{ display: flex; flex-direction: column; gap: 9px; }}
  .rec-item {{ display: flex; align-items: flex-start; gap: 10px; font-size: 0.82rem; color: var(--muted); line-height: 1.5; }}
  .rec-dot {{ width: 5px; height: 5px; border-radius: 50%; background: var(--accent); flex-shrink: 0; margin-top: 7px; }}
  .disclaimer {{
    background: var(--gold-light);
    border: 1px solid #e8d48055;
    border-left: 3px solid var(--gold);
    border-radius: 8px; padding: 12px 16px;
    font-size: 0.75rem; color: #7a6020;
    margin-bottom: 12px; line-height: 1.5;
  }}
  .print-btn {{
    display: block; width: 100%; padding: 13px;
    background: var(--text); color: #fff; border: none;
    border-radius: 9px; font-family: 'DM Sans', sans-serif;
    font-size: 0.85rem; font-weight: 500; letter-spacing: 0.5px;
    cursor: pointer; transition: opacity 0.2s;
  }}
  .print-btn:hover {{ opacity: 0.83; }}
  @keyframes fadeUp {{
    from {{ opacity: 0; transform: translateY(10px); }}
    to   {{ opacity: 1; transform: translateY(0); }}
  }}
  @media print {{
    body {{ padding: 0; background: white; }}
    .print-btn {{ display: none; }}
  }}
</style>
</head>
<body>

<div class="report-header">
  <div>
    <div class="report-title">Plan <em>Nutricional</em></div>
    <div style="font-size:0.68rem;color:var(--muted);margin-top:3px;text-transform:uppercase;letter-spacing:1px;">Informe personalizado</div>
  </div>
  <div class="report-meta">
    <strong>{datos['nombre']}</strong>
    {date.today().strftime('%d de %B de %Y')}
  </div>
</div>

<div class="top-grid">
  <div class="stat-card" style="animation-delay:0s">
    <div class="stat-label">Índice de Masa Corporal</div>
    <div class="stat-value">{imc}</div>
    <div class="imc-badge">{clasif_imc}</div>
  </div>
  <div class="stat-card" style="animation-delay:0.06s">
    <div class="stat-label">Composición corporal</div>
    <div class="stat-value">{datos['peso']}<small> kg</small></div>
    <div class="stat-sub">{datos['altura_cm']} cm &nbsp;&middot;&nbsp; {datos['edad']} años</div>
  </div>
  <div class="stat-card dark" style="animation-delay:0.12s">
    <div class="stat-label">Calorías objetivo</div>
    <div class="stat-value">{cal_obj}<small> kcal</small></div>
    <div class="stat-sub">{ajuste_txt}</div>
  </div>
</div>

<div class="energy-row">
  <div class="stat-card" style="animation-delay:0.14s">
    <div class="stat-label">Tasa Metabólica Basal</div>
    <div class="stat-value">{round(tmb)}<small> kcal</small></div>
    <div class="stat-sub">Fórmula Mifflin-St Jeor</div>
  </div>
  <div class="stat-card" style="animation-delay:0.17s">
    <div class="stat-label">Gasto Energético Total</div>
    <div class="stat-value">{round(get)}<small> kcal</small></div>
    <div class="stat-sub">Con factor de actividad</div>
  </div>
  <div class="stat-card" style="animation-delay:0.20s">
    <div class="stat-label">Comidas al día</div>
    <div class="stat-value">{len(dieta)}</div>
    <div class="stat-sub">Distribución optimizada</div>
  </div>
</div>

<div class="macros-card">
  <div class="section-label">Distribución de macronutrientes</div>
  <div class="macros-grid">
    <div>
      <div class="macro-name">Proteínas</div>
      <div class="macro-val">{prot_g}<small>g</small></div>
      <div class="macro-track"><div class="macro-fill fill-prot" style="width:{int(pp*100)}%"></div></div>
      <div class="macro-pct">{int(pp*100)}% de las calorías totales</div>
    </div>
    <div>
      <div class="macro-name">Carbohidratos</div>
      <div class="macro-val">{carb_g}<small>g</small></div>
      <div class="macro-track"><div class="macro-fill fill-carb" style="width:{int(cp*100)}%"></div></div>
      <div class="macro-pct">{int(cp*100)}% de las calorías totales</div>
    </div>
    <div>
      <div class="macro-name">Grasas</div>
      <div class="macro-val">{gras_g}<small>g</small></div>
      <div class="macro-track"><div class="macro-fill fill-fat" style="width:{int(fp*100)}%"></div></div>
      <div class="macro-pct">{int(fp*100)}% de las calorías totales</div>
    </div>
  </div>
</div>

<div class="section" style="animation-delay:0.25s">
  <div class="section-label">Plan alimenticio diario</div>
  {meals_html}
</div>

<div class="section" style="animation-delay:0.32s">
  <div class="section-label">Resumen calórico</div>
  <div class="summary-row">
    <span class="summary-key">Total del plan</span>
    <span class="summary-val">{total_cal} kcal</span>
  </div>
  <div class="summary-row">
    <span class="summary-key">Objetivo diario</span>
    <span class="summary-val">{cal_obj} kcal</span>
  </div>
  <div class="summary-row">
    <span class="summary-key">Balance</span>
    <span class="summary-val" style="color:{dif_color}">{dif_label}</span>
  </div>
</div>

{shop_html}

<div class="section" style="animation-delay:0.44s">
  <div class="section-label">Recomendaciones generales</div>
  <div class="rec-list">
    <div class="rec-item"><div class="rec-dot"></div>Consume entre 2.0 y 2.5 litros de agua al día, distribuidos a lo largo de la jornada.</div>
    <div class="rec-item"><div class="rec-dot"></div>Prioriza alimentos integrales y mínimamente procesados en cada comida.</div>
    <div class="rec-item"><div class="rec-dot"></div>Distribuye la ingesta de proteínas en todas las comidas para optimizar la síntesis muscular.</div>
    <div class="rec-item"><div class="rec-dot"></div>Realiza al menos 150 minutos de actividad física moderada a la semana.</div>
    <div class="rec-item"><div class="rec-dot"></div>Consulta a un nutricionista certificado para ajustes personalizados según tu evolución.</div>
  </div>
</div>

<div class="disclaimer">
  Este informe es de carácter orientativo y no reemplaza la consulta con un profesional de la salud. Para condiciones médicas específicas, consulta siempre a un médico o nutricionista habilitado.
</div>

<button class="print-btn" onclick="window.print()">Descargar como PDF</button>

</body>
</html>"""


# ── STREAMLIT CONFIG ──────────────────────────────────────────────────────────

st.set_page_config(layout="wide", page_title="NutriPlan", page_icon="🥗")

st.markdown("""
<link href="https://fonts.googleapis.com/css2?family=DM+Serif+Display:ital@0;1&family=DM+Sans:opsz,wght@9..40,300;9..40,400;9..40,500;9..40,600&display=swap" rel="stylesheet">
<style>
  #MainMenu, footer, header { visibility: hidden; }
  .block-container { padding-top: 2.5rem !important; padding-bottom: 2rem !important; }
  .stApp { background: #f7f6f3; }

  /* SIDEBAR */
  [data-testid="stSidebar"] { background: #111110 !important; border-right: none !important; }
  [data-testid="stSidebar"] p,
  [data-testid="stSidebar"] span,
  [data-testid="stSidebar"] div,
  [data-testid="stSidebar"] label { color: #c8c5bf !important; }
  [data-testid="stSidebar"] .stTextInput input,
  [data-testid="stSidebar"] .stNumberInput input {
    background: #1e1e1c !important;
    border: 1px solid #2e2e2b !important;
    color: #e8e5df !important;
    border-radius: 8px !important;
  }
  [data-testid="stSidebar"] .stSelectbox > div > div {
    background: #1e1e1c !important;
    border: 1px solid #2e2e2b !important;
    border-radius: 8px !important;
    color: #e8e5df !important;
  }
  [data-testid="stSidebar"] .stMultiSelect > div {
    background: #1e1e1c !important;
    border: 1px solid #2e2e2b !important;
    border-radius: 8px !important;
  }
  [data-testid="stSidebar"] label {
    font-size: 0.7rem !important;
    text-transform: uppercase;
    letter-spacing: 0.8px;
    color: #6b6860 !important;
  }

  .sidebar-brand {
    font-family: 'DM Serif Display', serif;
    font-size: 1.6rem;
    color: #ffffff !important;
    padding-bottom: 20px;
    border-bottom: 1px solid #2e2e2b;
    margin-bottom: 4px;
  }
  .sidebar-brand em { font-style: italic; color: #7ab872 !important; }
  .sidebar-section {
    font-size: 0.6rem;
    text-transform: uppercase;
    letter-spacing: 1.5px;
    color: #4a4a47 !important;
    margin: 18px 0 6px 0;
    font-weight: 600;
  }

  /* BUTTON */
  .stButton > button {
    background: #2d5a27 !important;
    color: white !important;
    border: none !important;
    border-radius: 9px !important;
    padding: 13px 20px !important;
    font-family: 'DM Sans', sans-serif !important;
    font-size: 0.85rem !important;
    font-weight: 500 !important;
    letter-spacing: 0.4px !important;
    width: 100% !important;
    margin-top: 6px !important;
  }
  .stButton > button:hover { opacity: 0.88 !important; }

  /* HERO */
  .main-hero {
    font-family: 'DM Serif Display', serif;
    font-size: 3.2rem;
    color: #1a1a18;
    line-height: 1.1;
    margin-bottom: 10px;
    letter-spacing: -0.5px;
  }
  .main-hero em { font-style: italic; color: #2d5a27; }
  .main-sub {
    font-size: 0.88rem;
    color: #6b6860;
    margin-bottom: 36px;
    font-weight: 300;
    font-family: 'DM Sans', sans-serif;
  }
</style>
""", unsafe_allow_html=True)

# ── SIDEBAR UI ────────────────────────────────────────────────────────────────

all_ingredient_names_list = get_all_base_ingredients_for_widget()

with st.sidebar:
    st.markdown('<div class="sidebar-brand">Nutri<em>Plan</em></div>', unsafe_allow_html=True)

    st.markdown('<div class="sidebar-section">Datos personales</div>', unsafe_allow_html=True)
    nombre = st.text_input('Nombre', value='Usuario', placeholder="Tu nombre completo")

    col1, col2 = st.columns(2)
    with col1:
        peso = st.number_input('Peso (kg)', min_value=30.0, max_value=300.0, value=70.0, step=0.1)
    with col2:
        altura_cm = st.number_input('Altura (cm)', min_value=100.0, max_value=250.0, value=170.0, step=0.1)

    col3, col4 = st.columns(2)
    with col3:
        edad = st.number_input('Edad', min_value=10, max_value=100, value=30)
    with col4:
        sexo_disp = st.radio('Sexo', ['Masculino', 'Femenino'])
        sexo = 'm' if sexo_disp == 'Masculino' else 'f'

    st.markdown('<div class="sidebar-section">Actividad física</div>', unsafe_allow_html=True)
    actividad_map = {
        "Sedentario": "1",
        "Ligero (1-3 días/semana)": "2",
        "Moderado (3-5 días/semana)": "3",
        "Intenso (6-7 días/semana)": "4",
        "Muy intenso": "5"
    }
    actividad_disp = st.selectbox('Nivel de actividad', list(actividad_map.keys()), label_visibility="collapsed")
    actividad = actividad_map[actividad_disp]

    st.markdown('<div class="sidebar-section">Objetivo</div>', unsafe_allow_html=True)
    objetivo_map = {"Reducir peso corporal": "1", "Mantener peso actual": "2", "Ganar masa muscular": "3"}
    objetivo_disp = st.radio('Objetivo', list(objetivo_map.keys()), label_visibility="collapsed")
    objetivo = objetivo_map[objetivo_disp]

    st.markdown('<div class="sidebar-section">Preferencias alimenticias</div>', unsafe_allow_html=True)
    pref_map = {"Sin restricciones": "1", "Vegetariano": "2", "Vegano": "3",
                "Sin gluten": "4", "Bajo en sodio": "5", "Bajo en azúcar": "6"}
    pref_disp = st.selectbox('Preferencia', list(pref_map.keys()), label_visibility="collapsed")
    preferencia = pref_map[pref_disp]

    st.markdown('<div class="sidebar-section">Ingredientes disponibles</div>', unsafe_allow_html=True)
    user_selected = st.multiselect('Ingredientes', options=all_ingredient_names_list,
                                   label_visibility="collapsed", placeholder="Busca y selecciona...")

    st.markdown('<div class="sidebar-section">Estructura del plan</div>', unsafe_allow_html=True)
    comidas = st.number_input('Comidas por día', min_value=2, max_value=6, value=3, label_visibility="collapsed")

    st.markdown("<br>", unsafe_allow_html=True)
    generate_button = st.button('Generar plan nutricional', type='primary')

# ── MAIN CONTENT ──────────────────────────────────────────────────────────────

st.markdown('<div class="main-hero">Tu plan <em>nutricional</em><br>personalizado</div>', unsafe_allow_html=True)
st.markdown('<div class="main-sub">Completa tus datos en el panel lateral y genera tu informe en segundos.</div>', unsafe_allow_html=True)

if generate_button:
    with st.spinner("Calculando tu plan..."):
        datos = {"nombre": nombre, "peso": peso, "altura_cm": altura_cm,
                 "altura_m": altura_cm/100, "edad": edad, "sexo": sexo}

        imc = calcular_imc(peso, altura_cm/100)
        clasif_imc, color_imc = clasificar_imc(imc)
        tmb = calcular_tmb(peso, altura_cm, edad, sexo)
        factor = factor_actividad(actividad)
        get = calcular_get(tmb, factor)
        cal_obj, ajuste_txt = ajuste_calorico(get, objetivo, imc)
        prot_g, carb_g, gras_g, pp, cp, fp = distribuir_macros(cal_obj, objetivo)

        df_alimentos = cargar_alimentos(preferencia)

        if df_alimentos.empty:
            st.error("No se pudo cargar la base de datos. Verifica el archivo base_nutricional.xlsx")
        else:
            user_names = [i.strip().lower() for i in user_selected
                          if i.strip().lower() in df_alimentos["alimento"].str.lower().values]
            user_df = df_alimentos[df_alimentos["alimento"].str.lower().isin(user_names)]

            dieta, suggested = generar_dieta(df_alimentos, cal_obj, comidas, user_df)

            html = build_report_html(datos, imc, clasif_imc, color_imc, tmb, get,
                                     cal_obj, ajuste_txt, prot_g, carb_g, gras_g,
                                     pp, cp, fp, dieta, suggested)

            altura_total = 2000 + comidas * 300
            components.html(html, height=altura_total, scrolling=True)