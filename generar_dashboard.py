"""
Generador de Dashboard HTML - FARMAMIA
Lee la hoja REVISION del Excel y genera un archivo HTML interactivo.
Doble clic en el HTML para abrirlo, sin necesidad de servidor.
"""

import pandas as pd
import json
import webbrowser
import os
from datetime import datetime

EXCEL_PATH  = "Busqueda_Agil.xlsx"
SHEET_NAME  = "REVISION"
OUTPUT_HTML = "dashboard_farmamia.html"

print(f"\nLeyendo '{EXCEL_PATH}' - hoja '{SHEET_NAME}'...")

df = pd.read_excel(EXCEL_PATH, sheet_name=SHEET_NAME)
df.rename(columns={"fecha creaccion": "fecha_creacion"}, inplace=True)
df["fecha_creacion"] = pd.to_datetime(df["fecha_creacion"])
df = df.dropna(subset=["fecha_creacion"])  # Elimina filas sin fecha
df["mes_label"]      = df["fecha_creacion"].dt.strftime("%Y-%m")

# Etiqueta legible: "Dic 2025", "Ene 2026", etc.
MESES_ES = {1:"Ene",2:"Feb",3:"Mar",4:"Abr",5:"May",6:"Jun",
            7:"Jul",8:"Ago",9:"Sep",10:"Oct",11:"Nov",12:"Dic"}
df["mes_display"] = df["fecha_creacion"].apply(
    lambda d: f"{MESES_ES[d.month]} {d.year}"
)
df["dia"]            = df["fecha_creacion"].dt.strftime("%Y-%m-%d")
df["Tipo"]           = df["Tipo"].fillna("Sin tipo").str.strip()

total       = len(df)
total_nuevo = int((df["Tipo"] == "Nuevo").sum())
total_act   = int((df["Tipo"] == "Actualizacion").sum())
fecha_gen   = datetime.now().strftime("%d/%m/%Y %H:%M")

registros_json = json.dumps(df[["mes_label","mes_display","dia","Tipo"]].to_dict(orient="records"), ensure_ascii=False)
tipos_json     = json.dumps(sorted(df["Tipo"].unique().tolist()), ensure_ascii=False)

html = f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard Productos · FARMAMIA</title>
<script src="https://cdn.plot.ly/plotly-2.27.0.min.js"></script>
<link href="https://fonts.googleapis.com/css2?family=Barlow+Condensed:wght@400;600;700;800&family=Barlow:wght@400;500;600&display=swap" rel="stylesheet">
<style>
  *, *::before, *::after {{ box-sizing: border-box; margin: 0; padding: 0; }}
  :root {{
    --navy:   #0B2E4E;
    --navy2:  #0D3B66;
    --teal:   #0ABFB8;
    --orange: #F4845F;
    --blue:   #3A86FF;
    --fondo:  #EEF2F7;
    --card:   #FFFFFF;
    --texto:  #1A2740;
    --muted:  #6B7A99;
    --borde:  #D8E2F0;
  }}
  body {{ background: var(--fondo); font-family: 'Barlow', sans-serif; color: var(--texto); min-height: 100vh; }}

  /* HEADER */
  header {{
    background: linear-gradient(135deg, var(--navy) 0%, #1a4f82 100%);
    padding: 0 40px;
    display: flex; align-items: center; justify-content: space-between;
    gap: 20px; flex-wrap: wrap;
    box-shadow: 0 4px 24px rgba(0,0,0,0.18);
    position: relative; overflow: hidden; min-height: 90px;
  }}
  header::before {{
    content:''; position:absolute; top:-60px; right:-60px;
    width:220px; height:220px; border-radius:50%;
    background:rgba(10,191,184,0.08); pointer-events:none;
  }}
  .header-left h1 {{
    font-family:'Barlow Condensed',sans-serif; font-size:28px;
    font-weight:800; color:#fff; letter-spacing:0.5px;
  }}
  .header-left p {{ font-size:13px; color:var(--teal); margin-top:4px; font-weight:500; }}
  .header-right {{ display:flex; align-items:center; gap:16px; flex-wrap:wrap; }}
  .badge-gen {{ font-size:11px; color:rgba(255,255,255,0.5); text-align:right; }}

  /* BANNER ACTUALIZAR */
  .banner-update {{
    background: linear-gradient(90deg, #fff8f0 0%, #fff3e8 100%);
    border-left: 4px solid var(--orange);
    border-radius: 10px;
    padding: 14px 20px;
    margin-bottom: 20px;
    display: flex; align-items: center; gap: 14px; flex-wrap: wrap;
  }}
  .banner-update .icon {{ font-size: 22px; }}
  .banner-update .text strong {{ color: var(--navy2); font-size: 14px; display: block; }}
  .banner-update .text span {{ font-size: 12px; color: var(--muted); }}
  .banner-update code {{
    background: var(--navy2); color: var(--teal);
    font-family: 'Courier New', monospace; font-size: 13px;
    padding: 4px 10px; border-radius: 6px; letter-spacing: 0.3px;
    margin-left: auto;
  }}

  /* LAYOUT */
  .main {{ max-width:1440px; margin:0 auto; padding:28px 32px 48px; }}

  /* KPIs */
  .kpi-row {{ display:grid; grid-template-columns:repeat(auto-fit,minmax(200px,1fr)); gap:16px; margin-bottom:20px; }}
  .kpi-card {{
    background:var(--card); border-radius:14px; padding:20px 24px;
    border:1px solid var(--borde); box-shadow:0 2px 12px rgba(11,46,78,0.06);
    position:relative; overflow:hidden; transition:transform .2s,box-shadow .2s;
  }}
  .kpi-card:hover {{ transform:translateY(-2px); box-shadow:0 6px 20px rgba(11,46,78,0.1); }}
  .kpi-card::before {{ content:''; position:absolute; top:0;left:0;right:0; height:3px; border-radius:14px 14px 0 0; }}
  .kpi-card.total::before {{ background:var(--teal); }}
  .kpi-card.nuevo::before {{ background:var(--orange); }}
  .kpi-card.actual::before {{ background:var(--blue); }}
  .kpi-label {{ font-size:12px; color:var(--muted); font-weight:600; text-transform:uppercase; letter-spacing:0.8px; }}
  .kpi-value {{ font-family:'Barlow Condensed',sans-serif; font-size:42px; font-weight:800; line-height:1; margin:6px 0 2px; }}
  .kpi-card.total .kpi-value {{ color:var(--teal); }}
  .kpi-card.nuevo .kpi-value {{ color:var(--orange); }}
  .kpi-card.actual .kpi-value {{ color:var(--blue); }}
  .kpi-sub {{ font-size:12px; color:var(--muted); }}

  /* FILTRO TOP */
  .filtros-bar {{
    background:var(--card); border-radius:14px; padding:18px 24px;
    margin-bottom:20px; border:1px solid var(--borde);
    box-shadow:0 2px 12px rgba(11,46,78,0.06);
    display:flex; gap:24px; align-items:flex-end; flex-wrap:wrap;
  }}
  .filtro-grupo {{ display:flex; flex-direction:column; gap:6px; }}
  .filtro-grupo label {{ font-size:12px; font-weight:700; color:var(--muted); text-transform:uppercase; letter-spacing:0.7px; }}
  select {{
    font-family:'Barlow',sans-serif; font-size:14px; font-weight:500;
    color:var(--texto); background:var(--fondo);
    border:1.5px solid var(--borde); border-radius:8px;
    padding:8px 36px 8px 12px; cursor:pointer; outline:none; appearance:none;
    background-image:url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='12' height='8' viewBox='0 0 12 8'%3E%3Cpath d='M1 1l5 5 5-5' stroke='%236B7A99' stroke-width='1.5' fill='none' stroke-linecap='round'/%3E%3C/svg%3E");
    background-repeat:no-repeat; background-position:right 12px center;
    min-width:180px; transition:border-color .2s;
  }}
  select:focus {{ border-color:var(--teal); }}

  /* CHART CARDS */
  .chart-card {{
    background:var(--card); border-radius:14px; padding:24px 24px 8px;
    margin-bottom:20px; border:1px solid var(--borde);
    box-shadow:0 2px 12px rgba(11,46,78,0.06);
  }}
  .chart-header {{
    display:flex; align-items:flex-start; justify-content:space-between;
    flex-wrap:wrap; gap:12px; margin-bottom:4px;
  }}
  .chart-title {{ font-family:'Barlow Condensed',sans-serif; font-size:18px; font-weight:700; color:var(--navy2); letter-spacing:0.3px; }}
  .chart-sub {{ font-size:12px; color:var(--muted); margin-bottom:16px; margin-top:2px; }}

  /* FILTRO INLINE en gráfico diario */
  .filtro-inline {{
    display:flex; align-items:center; gap:10px; flex-wrap:wrap;
  }}
  .filtro-inline label {{ font-size:12px; font-weight:700; color:var(--muted); text-transform:uppercase; letter-spacing:0.7px; white-space:nowrap; }}
  .filtro-inline select {{ min-width:160px; }}
  .tag-mes {{
    display:inline-block; background:var(--teal); color:#fff;
    font-size:11px; font-weight:700; padding:3px 10px;
    border-radius:20px; letter-spacing:0.4px;
    cursor:pointer; transition:opacity .2s;
  }}
  .tag-mes:hover {{ opacity:0.8; }}

  footer {{ text-align:center; padding:24px; font-size:12px; color:var(--muted); }}
  .plotly-graph-div {{ width:100% !important; }}

  @media (max-width: 768px) {{
    header {{ padding: 16px 20px; min-height: auto; }}
    .header-left h1 {{ font-size: 20px; }}
    .badge-gen {{ display: none; }}
    .main {{ padding: 16px 16px 40px; }}
    .kpi-value {{ font-size: 32px; }}
    .filtros-bar {{ gap: 14px; padding: 14px 16px; }}
    select {{ min-width: 100%; }}
    .filtro-grupo {{ width: 100%; }}
    .banner-update code {{ margin-left: 0; width: 100%; text-align: center; }}
    .chart-card {{ padding: 16px 12px 8px; }}
  }}

  @media (max-width: 480px) {{
    .header-left h1 {{ font-size: 17px; }}
    .header-left p {{ font-size: 11px; }}
    .kpi-label {{ font-size: 11px; }}
    .kpi-value {{ font-size: 28px; }}
    .chart-title {{ font-size: 15px; }}
    .chart-sub {{ font-size: 11px; }}
  }}
</style>
</head>
<body>

<header>
  <div class="header-left">
    <h1>📦 Dashboard · Productos Revisados</h1>
    <p>FARMAMIA CIA LTDA · Hoja: REVISION · Generado el {fecha_gen}</p>
  </div>
  <div class="header-right">
    <div class="badge-gen">Última generación<br><strong style="color:#fff">{fecha_gen}</strong></div>

  </div>
</header>

<div class="main">

  <!-- BANNER ACTUALIZAR -->
  <div class="banner-update">
    <div class="icon">🔄</div>
    <div class="text">
      <strong>¿Actualizaste el Excel?</strong>
      <span>Cierra el Excel, ejecuta el script de nuevo y este archivo se regenerará con los datos más recientes.</span>
    </div>
    <code>python generar_dashboard.py</code>
  </div>

  <!-- KPIs -->
  <div class="kpi-row">
    <div class="kpi-card total">
      <div class="kpi-label">Total revisados</div>
      <div class="kpi-value" id="kpi-total">{total:,}</div>
      <div class="kpi-sub">productos en la selección</div>
    </div>
    <div class="kpi-card nuevo">
      <div class="kpi-label">Nuevos</div>
      <div class="kpi-value" id="kpi-nuevo">{total_nuevo:,}</div>
      <div class="kpi-sub">registros nuevos</div>
    </div>
    <div class="kpi-card actual">
      <div class="kpi-label">Actualizaciones</div>
      <div class="kpi-value" id="kpi-actual">{total_act:,}</div>
      <div class="kpi-sub">productos actualizados</div>
    </div>
  </div>

  <!-- FILTRO TOP (solo Tipo) -->
  <div class="filtros-bar">
    <div class="filtro-grupo">
      <label>🔖 Tipo</label>
      <select id="sel-tipo"><option value="__ALL__">Todos los tipos</option></select>
    </div>
    <div class="filtro-grupo">
      <label>📅 Mes</label>
      <select id="sel-mes-top"><option value="__ALL__">Todos los meses</option></select>
    </div>
    <div style="margin-left:auto; align-self:flex-end;">
      <button id="btn-borrar" onclick="borrarSegmentacion()" style="
        font-family:'Barlow',sans-serif; font-size:13px; font-weight:700;
        background:#fff; color:#0D3B66;
        border:2px solid #D8E2F0; border-radius:8px;
        padding:8px 18px; cursor:pointer; display:flex; align-items:center; gap:8px;
        transition:all .2s; white-space:nowrap;
      " onmouseover="this.style.borderColor='#F4845F';this.style.color='#F4845F';"
         onmouseout="this.style.borderColor='#D8E2F0';this.style.color='#0D3B66';">
        ✕ Borrar segmentación
      </button>
    </div>
  </div>

  <!-- GRÁFICO MENSUAL TOTAL -->
  <div class="chart-card">
    <div class="chart-header">
      <div>
        <div class="chart-title">📅 Productos revisados por Mes</div>
        <div class="chart-sub">Total de productos revisados cada mes · Haz clic en una barra para ver el detalle diario</div>
      </div>
    </div>
    <div id="graf-mensual"></div>
  </div>

  <!-- GRÁFICO NUEVOS vs ACTUALIZACIONES -->
  <div class="chart-card">
    <div class="chart-header">
      <div>
        <div class="chart-title">📊 Nuevos vs Actualizaciones por Mes</div>
        <div class="chart-sub">Comparativo mensual entre productos nuevos y actualizados</div>
      </div>
    </div>
    <div id="graf-tipos"></div>
  </div>

  <!-- GRÁFICO DIARIO -->
  <div class="chart-card">
    <div class="chart-header">
      <div>
        <div class="chart-title">📆 Productos revisados por Día</div>
        <div class="chart-sub">Detalle diario según los filtros seleccionados arriba</div>
      </div>
    </div>
    <div id="graf-diario"></div>
  </div>

</div>

<footer>FARMAMIA CIA LTDA · Para actualizar ejecuta: <strong>python generar_dashboard.py</strong> · Generado el {fecha_gen}</footer>

<script>
const DATOS = {registros_json};
const TIPOS_DISPONIBLES = {tipos_json};

const C_NAVY   = '#0D3B66';
const C_TEAL   = '#0ABFB8';
const C_ORANGE = '#F4845F';
const C_BLUE   = '#3A86FF';
const FONT     = 'Barlow, Arial, sans-serif';

const colorTipo = t => t === 'Nuevo' ? C_ORANGE : t === 'Actualizacion' ? C_BLUE : '#999';

const layoutBase = (xTitle, yTitle, h=380) => ({{
  plot_bgcolor:'#fff', paper_bgcolor:'#fff',
  font: {{ family:FONT, color:'#1A2740', size:13 }},
  margin: {{ t:16, b:70, l:60, r:20 }},
  height: h,
  bargap: 0.3,
  xaxis: {{ title:xTitle, tickangle:-35, showgrid:false, linecolor:'#D8E2F0', tickfont:{{size:12}} }},
  yaxis: {{ title:yTitle, showgrid:true, gridcolor:'#EEF2F7', zeroline:false }},
  hoverlabel: {{ bgcolor:C_NAVY, font:{{color:'#fff',family:FONT}} }},
  legend: {{ orientation:'h', y:1.1, x:1, xanchor:'right',
             bgcolor:'rgba(255,255,255,0.9)', bordercolor:'#D8E2F0', borderwidth:1 }}
}});

function filtrarDatos(tipo) {{
  return tipo === '__ALL__' ? DATOS : DATOS.filter(d => d.Tipo === tipo);
}}
function agrupar(arr, campo) {{
  const m = {{}};
  arr.forEach(d => {{ m[d[campo]] = (m[d[campo]] || 0) + 1; }});
  return Object.entries(m).sort((a,b) => a[0].localeCompare(b[0]));
}}
function formatDia(d) {{
  const [y,mo,di] = d.split('-');
  const meses = ['Ene','Feb','Mar','Abr','May','Jun','Jul','Ago','Sep','Oct','Nov','Dic'];
  return di + ' ' + meses[parseInt(mo)-1];
}}

// ── POBLAR SELECTS ────────────────────────────────────────────────
function poblarSelects() {{
  const selTipo = document.getElementById('sel-tipo');
  TIPOS_DISPONIBLES.forEach(t => {{
    const o = document.createElement('option');
    o.value = t; o.textContent = t; selTipo.appendChild(o);
  }});

  const mapaDisplay = {{}};
  DATOS.forEach(d => {{ mapaDisplay[d.mes_label] = d.mes_display; }});
  const meses = Object.keys(mapaDisplay).sort();

  ['sel-mes-top'].forEach(id => {{
    const sel = document.getElementById(id);
    meses.forEach(m => {{
      const o = document.createElement('option');
      o.value = m; o.textContent = mapaDisplay[m]; sel.appendChild(o);
    }});
  }});
}}

function actualizarKPIs(arr) {{
  document.getElementById('kpi-total').textContent  = arr.length.toLocaleString('es-EC');
  document.getElementById('kpi-nuevo').textContent  = arr.filter(d=>d.Tipo==='Nuevo').length.toLocaleString('es-EC');
  document.getElementById('kpi-actual').textContent = arr.filter(d=>d.Tipo==='Actualizacion').length.toLocaleString('es-EC');
}}

// ── GRÁFICO MENSUAL ───────────────────────────────────────────────
function agruparMensual(arr) {{
  // Agrupa respetando el orden cronológico y usa mes_display como etiqueta
  const mapa = {{}};
  arr.forEach(d => {{
    if (!mapa[d.mes_label]) mapa[d.mes_label] = {{ display: d.mes_display, count: 0 }};
    mapa[d.mes_label].count++;
  }});
  return Object.entries(mapa).sort((a,b) => a[0].localeCompare(b[0]));
}}

function redibujarTodo(tipo, mes) {{
  actualizarKPIs(filtrarDatosFull(tipo, mes));
  dibujarMensual(tipo, mes);
  dibujarTipos(tipo, mes);
  dibujarDiario(tipo, mes);
}}

function filtrarDatosFull(tipo, mes) {{
  let arr = tipo === '__ALL__' ? DATOS : DATOS.filter(d => d.Tipo === tipo);
  if (mes && mes !== '__ALL__') arr = arr.filter(d => d.mes_label === mes);
  return arr;
}}

function dibujarMensual(tipo, mes) {{
  const arr  = tipo === '__ALL__' ? DATOS : DATOS.filter(d => d.Tipo === tipo);
  const g    = agruparMensual(arr);
  const xs   = g.map(e => e[1].display);
  const ys   = g.map(e => e[1].count);
  const keys = g.map(e => e[0]);
  const cols = keys.map(k => (mes && mes !== '__ALL__' && k === mes) ? C_TEAL : C_NAVY);

  Plotly.react('graf-mensual', [{{
    type:'bar', x:xs, y:ys,
    marker:{{ color:cols, line:{{color:C_TEAL, width:1.5}} }},
    text:ys, textposition:'inside',
    textfont:{{size:12, color:'#fff', family:FONT}},
    insidetextanchor:'end',
    hovertemplate:'<b>%{{x}}</b><br>Revisados: %{{y}}<extra></extra>',
    customdata: keys,
  }}], {{
    ...layoutBase('Mes','Cantidad',370),
    xaxis: {{ ...layoutBase().xaxis, type:'category', tickangle:-30 }},
    bargap: 0.35,
  }}, {{responsive:true, displayModeBar:false}});

  document.getElementById('graf-mensual').on('plotly_click', data => {{
    const mesKey = data.points[0].customdata;
    document.getElementById('sel-mes-top').value = mesKey;
    redibujarTodo(document.getElementById('sel-tipo').value, mesKey);
  }});
}}

// ── GRÁFICO TIPOS ────────────────────────────────────────────────
function dibujarTipos(tipo, mes) {{
  const mapaDisplay = {{}};
  DATOS.forEach(d => {{ mapaDisplay[d.mes_label] = d.mes_display; }});
  const meses  = (mes && mes !== '__ALL__') ? [mes] : Object.keys(mapaDisplay).sort();
  const labels = meses.map(m => mapaDisplay[m]);
  const tiposF = (tipo !== '__ALL__') ? [tipo] : TIPOS_DISPONIBLES;

  const traces = tiposF.map(t => {{
    const conteo = {{}};
    DATOS.filter(d => d.Tipo === t).forEach(d => {{ conteo[d.mes_label] = (conteo[d.mes_label]||0)+1; }});
    const ys = meses.map(m => conteo[m]||0);
    return {{
      type:'bar', name:t, x:labels, y:ys,
      marker:{{color:colorTipo(t), opacity:0.92}},
      text:ys.map(v => v>0 ? String(v) : ''), textposition:'inside',
      textfont:{{size:11, color:'#fff', family:FONT}},
      insidetextanchor:'end',
      hovertemplate:`<b>%{{x}}</b><br>${{t}}: %{{y}}<extra></extra>`,
    }};
  }});

  Plotly.react('graf-tipos', traces, {{
    ...layoutBase('Mes','Cantidad',400),
    barmode:'group', bargap:0.2, bargroupgap:0.06,
    xaxis: {{ ...layoutBase().xaxis, type:'category', tickangle:-30 }},
  }}, {{responsive:true, displayModeBar:false}});
}}

// ── GRÁFICO DIARIO ────────────────────────────────────────────────
function dibujarDiario(tipo, mes) {{
  let arr = tipo === '__ALL__' ? DATOS : DATOS.filter(d => d.Tipo === tipo);
  if (mes && mes !== '__ALL__') arr = arr.filter(d => d.mes_label === mes);

  const g  = agrupar(arr, 'dia');
  const xs = g.map(e => formatDia(e[0]));
  const ys = g.map(e => e[1]);

  Plotly.react('graf-diario', [{{
    type:'bar', x:xs, y:ys,
    marker:{{ color:(mes&&mes!=='__ALL__') ? C_TEAL : C_BLUE, line:{{color:C_NAVY, width:1}} }},
    text:ys, textposition:'inside',
    textfont:{{size:12, color:'#fff', family:FONT}},
    insidetextanchor:'end',
    hovertemplate:'<b>%{{x}}</b><br>Revisados: %{{y}}<extra></extra>',
  }}], {{
    ...layoutBase((mes&&mes!=='__ALL__') ? 'Dias de '+mes : 'Fecha','Cantidad',390),
    bargap:0.25,
  }}, {{responsive:true, displayModeBar:false}});
}}

function borrarSegmentacion() {{
  document.getElementById('sel-tipo').value = '__ALL__';
  document.getElementById('sel-mes-top').value = '__ALL__';
  redibujarTodo('__ALL__', '__ALL__');
}}

// ── EVENTOS ──────────────────────────────────────────────────────
function init() {{
  poblarSelects();
  redibujarTodo('__ALL__', '__ALL__');

  document.getElementById('sel-tipo').addEventListener('change', function() {{
    redibujarTodo(this.value, document.getElementById('sel-mes-top').value);
  }});

  document.getElementById('sel-mes-top').addEventListener('change', function() {{
    redibujarTodo(document.getElementById('sel-tipo').value, this.value);
  }});
}}

window.addEventListener('DOMContentLoaded', init);
</script>
</body>
</html>"""

with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
    f.write(html)

print(f"HTML generado: {OUTPUT_HTML} ({total} registros)")
webbrowser.open(os.path.abspath(OUTPUT_HTML))