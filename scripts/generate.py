#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador estatico del "Pulso de Pauta BRUM" para Netlify.
"""
import json
import os
import sys
import datetime

HERE = os.path.dirname(os.path.abspath(__file__))


def load(name):
    with open(os.path.join(HERE, name), encoding='utf-8') as f:
        return json.load(f)


def parse_num(s):
    if s is None:
        return None
    t = str(s).strip()
    if t == '' or 'DIV' in t:
        return None
    t = t.replace('$', '').replace(' ', '').replace('%', '')
    if t == '' or t == '-':
        return None
    t = t.replace('.', '').replace(',', '.')
    try:
        return float(t)
    except ValueError:
        return None


def build_meta_rows(raw):
    rows = []
    for e in raw:
        if e.get('effective_status') != 'ACTIVE':
            continue
        spend = float(e.get('amount_spent', {}).get('value') or 0)
        if not spend:
            continue
        indicator = (e.get('results') or {}).get('indicator') or ''
        if 'leadgen' in indicator or 'fb_pixel_lead' in indicator:
            resultado_tipo = 'leads'
        elif 'landing_page_view' in indicator:
            resultado_tipo = 'vistas_landing'
        elif 'brum_unidad_whatsapp' in indicator:
            resultado_tipo = 'clics_whatsapp'
        elif 'messaging_conversation_started' in indicator:
            resultado_tipo = 'conversaciones'
        elif indicator == 'profile_visit_view':
            resultado_tipo = 'visitas_perfil'
        else:
            resultado_tipo = 'otro'
        resultado = None
        results = e.get('results') or {}
        if results.get('values'):
            resultado = float(results['values'][0]['value'])
        elif results.get('value') not in (None, 'Not available'):
            resultado = float(results['value'])
        cpl = None
        cpr = (e.get('cost_per_result') or {}).get('value')
        if cpr is not None and not (isinstance(cpr, str) and cpr.startswith('Not available')):
            cpl = float(cpr)
        rows.append({
            'campana': e['name'], 'estado': 'Activa', 'gasto': spend, 'objetivo': e.get('objective') or '',
            'resultado_tipo': resultado_tipo, 'resultado': resultado, 'cpl': cpl,
        })
    return rows


def build_google_rows(raw):
    rows = []
    # 04/12: la planilla de Tomás trae el % de impresiones perdidas como fracción (0.27 = 27%)
    # y la tarea lo marca con "lost_budget_fraction": true. Looker y la planilla puente ya vienen en %.
    factor = 100.0 if raw.get('lost_budget_fraction') else 1.0
    for c in raw.get('by_campaign', []):
        conv = float(c.get('conversions') or 0)
        spend = float(c.get('spend') or 0)
        perd = c.get('lost_budget_pct')
        rows.append({
            'campana': c['name'], 'gasto': spend, 'conversiones': conv, 'estado': c.get('status'),
            'perdido_presupuesto': (float(perd) * factor) if perd is not None else None,
            'cpa': (spend / conv) if conv > 0 else None,
        })
    return rows


def google_visibles(rows, mes_cerrado=False):
    """04/12 (Agos): en las tablas solo van las campañas de Google con gasto en el mes y activas
    (ENABLED). En el cierre de mes alcanza con que hayan gastado. Los totales siguen sumando todas."""
    return [r for r in rows if r['gasto'] > 0 and (mes_cerrado or not r.get('estado') or r['estado'] == 'ENABLED')]


def nota_ocultas(rows, visibles, colspan):
    ocultas = [r for r in rows if r['gasto'] > 0 and r not in visibles]
    if not ocultas:
        return ''
    return ('<tr><td colspan="{c}" class="wrap note">{n} campaña(s) pausada(s) que gastaron en el mes no se listan '
            '({g}); sí suman en los totales.</td></tr>').format(
        c=colspan, n=len(ocultas), g=money(sum(r['gasto'] for r in ocultas)))


def build_excel_rows(values):
    data_rows = values[4:]
    rows = []
    for r in data_rows:
        def g(i):
            return r[i] if i < len(r) else None
        marca = g(0)
        if not marca:
            continue
        rows.append({
            'marca': marca,
            'objetivo_mes': parse_num(g(1)),
            'leads_reales': parse_num(g(2)),
            'proyectado_fin_mes': parse_num(g(6)),
            'ventas': parse_num(g(4)),
            'inv_total': parse_num(g(7)),
            'cpl_total': parse_num(g(8)),
            'google_pauta_leads': parse_num(g(20)),
            'google_pauta_inv': parse_num(g(21)),
            'meta_op_leads': parse_num(g(27)),
            'meta_op_inv': parse_num(g(28)),
            'meta_form_leads': parse_num(g(34)),
            'meta_form_inv': parse_num(g(35)),
            'wsp_leads': parse_num(g(44)),
            'wsp_inv': parse_num(g(45)),
        })
    return rows


# Definicion de canales para la tabla de "leads x canal": (nombre, idx_leads, idx_inversion,
# idx_ventas, idx_tasa_conv) sobre la fila TOTAL del Excel de Lu (misma hoja "INV x CONCE
# Proyeccion" que usa build_excel_rows). idx_inversion=None para canales organicos, que no
# tienen gasto de pauta asociado.
CHANNEL_DEFS = [
    ('Google Ads (pauta)', 20, 21, 24, 25),
    ('Meta Oportunidades', 27, 28, 31, 32),
    ('Meta Formulario', 34, 35, 38, 39),
    ('Filtrado de Leads / WhatsApp', 44, 45, 48, 49),
    ('Orgánico Google', 11, None, 12, 13),
    ('Orgánico Redes', 16, None, 17, 18),
    ('Otros orígenes', 40, None, 42, 43),
]


# 27/11 (Lu): las ventas por canal se toman de la pestaña Resumen (bloque del mes), que es
# donde Lu consolida el origen de cada venta. Las columnas de ventas por canal de
# "INV x CONCE Proyeccion" no coinciden con Resumen, así que solo se usan como respaldo.
RESUMEN_FILA_CANAL = {
    'Google Ads (pauta)': ['google ads'], 'Meta Oportunidades': ['meta oportunidades'],
    'Meta Formulario': ['meta formulario'], 'Filtrado de Leads / WhatsApp': ['whatsapp - filtrado'],
    'Orgánico Google': ['seo', 'seo organico'], 'Orgánico Redes': ['meta orgánico', 'meta organico'],
    'Otros orígenes': ['otros (directo, referido)', 'formularios sitio web', 'formulario interno'],
}


def build_channel_rows(excel_values, resumen_mes=None):
    total = next((r for r in excel_values[4:] if r and r[0] == 'TOTAL'), None)
    if not total:
        return [], None

    def g(i):
        return total[i] if i is not None and i < len(total) else None

    rows = []
    for nombre, i_leads, i_inv, i_ventas, i_tasa in CHANNEL_DEFS:
        leads = parse_num(g(i_leads))
        inv = parse_num(g(i_inv)) if i_inv is not None else None
        if resumen_mes:
            ventas = sum((resumen_mes.get(k) or {}).get('ventas') or 0 for k in RESUMEN_FILA_CANAL[nombre])
            tasa = (ventas / leads * 100) if leads else None
        else:
            ventas = parse_num(g(i_ventas))
            tasa = parse_num(g(i_tasa))
        cpl = (inv / leads) if (inv is not None and leads) else None
        rows.append({
            'canal': nombre, 'leads': leads, 'inversion': inv, 'cpl': cpl,
            'ventas': ventas, 'tasa_conv': tasa,
        })
    overall = {
        'canal': 'TOTAL (incluye orgánicos)',
        'leads': parse_num(g(2)), 'inversion': parse_num(g(7)), 'cpl': parse_num(g(8)),
        'ventas': parse_num(g(4)), 'tasa_conv': None,
    }
    # 01/12: el TOTAL de ventas sale siempre del Excel (fila TOTAL, columna VENTAS), igual que la
    # pestaña Comercial. El desglose por canal sale de Resumen; si no suma lo mismo, se aclara.
    overall['ventas_canal'] = sum(r['ventas'] or 0 for r in rows) if resumen_mes else None
    if overall['ventas'] is not None and overall['leads']:
        overall['tasa_conv'] = overall['ventas'] / overall['leads'] * 100
    return rows, overall


def calc_account_summary(excel_rows, meta_rows, google_rows, now):
    total = next((r for r in excel_rows if r['marca'] == 'TOTAL'), None)
    gasto_meta = sum(r['gasto'] for r in meta_rows)
    gasto_google = sum(r['gasto'] for r in google_rows)
    gasto_total = gasto_meta + gasto_google
    inv_excel = (total or {}).get('inv_total') or 0
    gap = gasto_total - inv_excel
    days_in_month = (datetime.date(now.year + (now.month == 12), (now.month % 12) + 1, 1) - datetime.timedelta(days=1)).day
    objetivo_mes = (total or {}).get('objetivo_mes')
    leads_totales = (total or {}).get('leads_reales')
    proyeccion_fin_mes = (total or {}).get('proyectado_fin_mes')
    return {
        'periodo_fin': now.strftime('%Y-%m-%d'),
        'dias_transcurridos': now.day,
        'dias_totales': days_in_month,
        'leads_totales': leads_totales,
        'ventas_totales': (total or {}).get('ventas'),
        'inversion_excel': inv_excel,
        'cpl_promedio': (total or {}).get('cpl_total'),
        'gasto_meta': gasto_meta,
        'gasto_google': gasto_google,
        'gasto_real_total': gasto_total,
        'gap_total': gap,
        'gap_pct': (gap / gasto_total * 100) if gasto_total else 0,
        'objetivo_mes': objetivo_mes,
        'avance_pct': (leads_totales / objetivo_mes * 100) if objetivo_mes and leads_totales is not None else None,
        'proyeccion_fin_mes': proyeccion_fin_mes,
        'proyeccion_pct': (proyeccion_fin_mes / objetivo_mes * 100) if objetivo_mes and proyeccion_fin_mes is not None else None,
    }


# CORREGIDO 20/11 segun aclaracion directa de Agos: Campana 1 (Prioritarios) y Campana 2
# (Generica BYD + no prioritarios) son un trabajo aparte que se le hace directamente a la
# terminal BYD, no a los concesionarios Brum. No corresponden a este tablero en absoluto:
# ni a los reportes de Meta, ni a la inversion total, ni al cruce con el Excel de Lu (nunca
# van a aparecer ahi). Se excluyen por completo de meta_rows en main() antes de cualquier
# calculo.
# 25/11 (Agos): se suma Campaña 3 — Escala Seal 5, que también es del negocio BYD terminal.
EXCLUDED_CAMPAIGN_NAMES = ['Campaña 1 — Prioritarios', 'Campaña 2 — Genérica BYD + no prioritarios',
                           'Campaña 3 — Escala Seal 5']
FORMULARIO_NAMES = ['Meta Formulario Por Marca']
TRAFICO_NAMES = ['Tráfico al Sitio', 'Orgánicas - Tráfico IG Perfil | Test', 'Organicas - Tráfico IG Perfil | Test', 'Remarketing']
FILTRADO_NAMES = ['Campañas Filtrado de Leads']


def _es_oportunidades_real(nombre):
    # Campanas "Leads <concesionario>" = la categoria real de Meta Oportunidades del Excel.
    # 25/11 (Agos): "Oportunidades en el sitio web" tambien cuenta como Meta Oportunidades.
    n = nombre.strip().lower()
    return n.startswith('leads ') or n.startswith('oportunidades')


def calc_excel_gap(excel_rows, meta_rows, google_rows):
    total = next((r for r in excel_rows if r['marca'] == 'TOTAL'), None)
    if not total:
        return []
    b_op = b_form = b_traf = b_filt = b_otros = 0.0
    for r in meta_rows:
        g = r['gasto']
        nombre = r['campana']
        if _es_oportunidades_real(nombre):
            b_op += g
        elif nombre in FORMULARIO_NAMES:
            b_form += g
        elif nombre in TRAFICO_NAMES:
            b_traf += g
        elif nombre in FILTRADO_NAMES:
            b_filt += g
        else:
            b_otros += g
    gasto_google = sum(r['gasto'] for r in google_rows)

    comps = [
        {'componente': 'Meta Oportunidades (Leads + concesionario) no cargado', 'monto': b_op - (total.get('meta_op_inv') or 0),
         'explicacion': 'Campanas "Leads + nombre del concesionario" y "Oportunidades en el sitio web" (la categoria de Oportunidades del Excel), contra lo que el Excel tiene cargado como inversion de Oportunidades.'},
        {'componente': 'Campañas de tráfico/engagement sin bucket en el Excel', 'monto': b_traf,
         'explicacion': 'Trafico al Sitio + Organicas IG + Remarketing no estan pensadas para generar leads trackeables asi que el Excel no les asigna bucket. Esperable - no es un error.'},
        {'componente': 'Meta Formulario — desfasaje de carga', 'monto': b_form - (total.get('meta_form_inv') or 0),
         'explicacion': 'El Excel va levemente atras del gasto real de Meta Formulario Por Marca (lag normal de uno o dos dias de carga).'},
        {'componente': 'Google Ads — el Excel usa un CPL fijo', 'monto': gasto_google - (total.get('google_pauta_inv') or 0),
         'explicacion': 'El Excel calcula la inversion de Google como leads reales multiplicados por un CPL fijo en vez de usar el gasto real de la plataforma. Es un artefacto de esa formula - no una medicion real de desfasaje.'},
        {'componente': 'Filtrado de Leads/WhatsApp — desfasaje menor', 'monto': b_filt - (total.get('wsp_inv') or 0),
         'explicacion': 'Mismo lag de carga que Meta Formulario - montos chicos.'},
    ]
    if abs(b_otros) > 1:
        comps.append({'componente': 'Campañas Meta sin clasificar', 'monto': b_otros,
                       'explicacion': 'Campana nueva, renombrada o pausada que este tablero todavia no clasifica en ningun bucket. Avisar para mapearla.'})
    gap_total = sum(c['monto'] for c in comps)
    for c in comps:
        c['pct_gap'] = (c['monto'] / gap_total * 100) if gap_total else 0
    return comps


def calc_dealer_cpl(excel_rows):
    total = next((r for r in excel_rows if r['marca'] == 'TOTAL'), None)
    if not total:
        return []
    inv_excel_total = total.get('inv_total') or 0
    avg_cpl = total.get('cpl_total')
    rows = []
    for r in excel_rows:
        if r['marca'] == 'TOTAL':
            continue
        inv = r.get('inv_total') or 0
        if inv <= 0:
            continue
        leads = r.get('leads_reales') or 0
        cpl = (inv / leads) if leads > 0 else None
        ratio = (cpl / avg_cpl) if (cpl is not None and avg_cpl) else None
        if ratio is None:
            estado = 'Sin datos'
        elif ratio > 2.0:
            estado = 'Revisar prioritario'
        elif ratio > 1.3:
            estado = 'Revisar'
        elif ratio > 1.0:
            estado = 'A vigilar'
        else:
            estado = 'OK'
        rows.append({
            'marca': r['marca'], 'inversion': inv,
            'pct_total': (inv / inv_excel_total * 100) if inv_excel_total else None,
            'cpl': cpl, 'vs_promedio': ratio, 'ventas': r.get('ventas'), 'estado': estado,
        })
    rows.sort(key=lambda r: -r['inversion'])
    return rows[:10]


def calc_alerts(meta_rows, google_rows):
    out = []
    for r in meta_rows:
        gasto = r['gasto']
        resultado = r['resultado']
        if gasto > 0 and (resultado is None or resultado == 0):
            out.append({'plataforma': 'Meta Ads', 'campana': r['campana'], 'gasto': gasto})
    for r in google_rows:
        if r['gasto'] > 0 and (r['conversiones'] or 0) == 0:
            out.append({'plataforma': 'Google Ads', 'campana': r['campana'], 'gasto': r['gasto']})
    out.sort(key=lambda r: -r['gasto'])
    return out


def money(v):
    if v is None:
        return '—'
    return '$' + format(round(v), ',').replace(',', '.')


def pct(v, dec=1):
    if v is None:
        return '—'
    return (f'{v:,.{dec}f}%').replace(',', '_').replace('.', ',').replace('_', '.')


def num(v):
    if v is None:
        return '—'
    return format(round(v), ',').replace(',', '.')


def esc(s):
    return (str(s).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))


RESULTADO_LABELS = {
    'leads': 'Leads', 'vistas_landing': 'Vistas de landing',
    'conversaciones': 'Conversaciones iniciadas', 'visitas_perfil': 'Visitas de perfil',
    'clics_whatsapp': 'Clics a WhatsApp (sitio)',
    'otro': 'Otro resultado',
}


def badge(estado):
    e = estado or ''
    if 'prioritario' in e.lower():
        cls = 'bad'
    elif e.lower().startswith('revisar') or 'vigilar' in e.lower():
        cls = 'warn'
    else:
        cls = 'ok'
    return f'<span class="badge {cls}">{esc(estado)}</span>'


# ---------------------------------------------------------------------------
# SEÑALES DE CUENTA (agregado 25/11). Tres indicadores con semáforo arriba de
# todo + comparación contra el valor de hace una semana (history.json).
# Archivos opcionales: resumen_values.json (pestaña "Resumen" del Excel de Lu),
# presupuesto.json ({"YYYY-MM": monto}) e history.json. Si faltan, la señal
# correspondiente muestra "Sin dato" en vez de abortar.
# ---------------------------------------------------------------------------
MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO',
         'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE']

# Umbrales de semáforo (fijos)
PROY_VERDE, PROY_AMARILLO = 100.0, 80.0          # % del objetivo proyectado
CPL_AMARILLO_MAX = 15.0                          # % arriba del mes anterior
GASTO_VERDE = (90.0, 105.0)                      # % del presupuesto proyectado
GASTO_AMARILLO = (80.0, 115.0)
ATRASADO_PCT = 60.0                              # concesionario "atrasado"


def load_optional(name, default):
    p = os.path.join(HERE, name)
    if not os.path.exists(p):
        return default
    try:
        with open(p, encoding='utf-8') as f:
            return json.load(f)
    except (ValueError, OSError):
        return default


def resumen_total_paid(values, month_idx):
    """Devuelve {'inv','leads','cpl'} de la fila 'Total Paid' del bloque del mes
    (month_idx 0-11) en la pestaña Resumen, o None si no está."""
    if not values:
        return None
    target = MESES[month_idx]
    in_block = False
    for r in values:
        label = (r[1] if len(r) > 1 else '').strip().upper()
        if label in MESES:
            in_block = (label == target)
            continue
        if in_block and label == 'TOTAL PAID':
            cpl = parse_num(r[4] if len(r) > 4 else None)
            if cpl is None:
                return None
            return {'inv': parse_num(r[2] if len(r) > 2 else None),
                    'leads': parse_num(r[3] if len(r) > 3 else None), 'cpl': cpl}
    return None


def _resumen_split(values):
    """Divide la pestaña Resumen en [(mes_idx, filas)] en el orden en que aparecen."""
    out = []
    for r in values or []:
        label = (r[1] if len(r) > 1 else '').strip().upper()
        if label in MESES:
            out.append((MESES.index(label), [r]))
        elif out:
            out[-1][1].append(r)
    return out


def merge_resumen(cur_values, prev_values, cur_month_idx):
    """03/12: Lu arma un archivo por mes y el Resumen del archivo nuevo trae el mes anterior
    copiado antes del cierre. Para los meses anteriores manda el archivo del mes anterior
    (resumen_prev_values.json); para el mes del Excel, el archivo actual."""
    if not prev_values:
        return cur_values
    prev = _resumen_split(prev_values)
    cur = _resumen_split(cur_values)
    vistos = {m for m, _ in prev if m != cur_month_idx}
    filas = []
    for m, rows in prev:
        if m != cur_month_idx:
            filas.extend(rows)
    for m, rows in cur:
        if m not in vistos:
            filas.extend(rows)
    return filas


def resumen_blocks(values):
    """Parsea la pestaña Resumen: {mes_idx: {nombre_fila_lower: {'inv','leads','ventas'}}}."""
    out, cur = {}, None
    for r in values or []:
        label = (r[1] if len(r) > 1 else '').strip()
        if label.upper() in MESES:
            cur = MESES.index(label.upper())
            out[cur] = {}
            continue
        if cur is None or not label or label.lower() in ('origen', 'canal'):
            continue
        out[cur][label.lower()] = {
            'nombre': label,
            'inv': parse_num(r[2] if len(r) > 2 else None),
            'leads': parse_num(r[3] if len(r) > 3 else None),
            'ventas': parse_num(r[5] if len(r) > 5 else None),
        }
    return out


CANALES_PAGOS = [('google ads', 'Google Ads'), ('meta formulario', 'Meta Formulario'),
                 ('meta oportunidades', 'Meta Oportunidades'), ('whatsapp - filtrado', 'WhatsApp filtrado')]


def render_costo_por_venta(blocks, now):
    """Costo por venta por canal del último mes cerrado + % inversión vs. % ventas."""
    idx = (now.month - 2) % 12
    b = blocks.get(idx)
    tp = (b or {}).get('total paid')
    if not b or not tp or not tp.get('inv') or not tp.get('ventas'):
        return '<tr><td colspan="6">Sin datos del mes anterior en la pestaña Resumen del Excel de Lu.</td></tr>', MESES[idx].capitalize()
    filas = []
    for key, nombre in CANALES_PAGOS:
        c = b.get(key)
        if not c or not c.get('inv'):
            continue
        ventas = c.get('ventas') or 0
        filas.append({'nombre': nombre, 'inv': c['inv'], 'ventas': ventas,
                      'cpv': (c['inv'] / ventas) if ventas else None,
                      'pinv': c['inv'] / tp['inv'] * 100, 'pven': ventas / tp['ventas'] * 100})
    validos = [f['cpv'] for f in filas if f['cpv']]
    mejor = min(validos) if validos else None
    tr = ''
    for f in sorted(filas, key=lambda f: (f['cpv'] is None, f['cpv'] or 0)):
        if f['cpv'] is None:
            cpv = 'sin ventas'
        else:
            cpv = money(f['cpv']) + (' <span class="badge ok">el más barato</span>' if f['cpv'] == mejor else '')
        diff = f['pven'] - f['pinv']
        if not f['ventas']:
            lectura = 'sin ventas en el mes'
        else:
            lectura = 'vende más de lo que gasta' if diff > 2 else ('gasta más de lo que vende' if diff < -2 else 'parejo')
        tr += ('<tr><td>{n}</td><td class="num">{inv}</td><td class="num">{v}</td><td class="num">{cpv}</td>'
               '<td class="num">{pi} / {pv}</td><td>{l}</td></tr>').format(
            n=esc(f['nombre']), inv=money(f['inv']), v=num(f['ventas']), cpv=cpv,
            pi=pct(f['pinv'], 0), pv=pct(f['pven'], 0), l=lectura)
    tr += ('<tr style="font-weight:600"><td>Total pauta</td><td class="num">{inv}</td><td class="num">{v}</td>'
           '<td class="num">{cpv}</td><td class="num">100% / 100%</td><td></td></tr>').format(
        inv=money(tp['inv']), v=num(tp['ventas']), cpv=money(tp['inv'] / tp['ventas']))
    return tr, MESES[idx].capitalize()


def render_historico(blocks, now, n=6):
    """Mini gráficos de los últimos n meses cerrados (fila Total Paid de Resumen)."""
    meses = []
    for k in range(n, 0, -1):
        idx = (now.month - 1 - k) % 12
        tp = (blocks.get(idx) or {}).get('total paid')
        if tp and tp.get('inv'):
            meses.append((MESES[idx][:3].capitalize(), tp))
    if not meses:
        return '<p class="section-note">Sin datos históricos en la pestaña Resumen del Excel de Lu.</p>'
    series = [
        ('Inversión en pauta', [tp['inv'] for _, tp in meses], money_m),
        ('Costo por lead de la pauta', [(tp['inv'] / tp['leads']) if tp.get('leads') else None for _, tp in meses],
         lambda v: '$' + f'{v / 1000:.1f}'.replace('.', ',') + 'k'),
        ('Costo por venta de la pauta', [(tp['inv'] / tp['ventas']) if tp.get('ventas') else None for _, tp in meses],
         lambda v: '$' + f'{v / 1000:.0f}' + 'k'),
    ]
    out = ''
    for titulo, vals, fmt in series:
        mx = max([v for v in vals if v] + [1])
        cols = ''
        for (lab, _), v in zip(meses, vals):
            h = (v / mx * 100) if v else 0
            cols += ('<div class="vcol"><span class="vval">{val}</span><div class="vbar-track">'
                     '<div class="vbar" style="height:{h:.0f}%"></div></div><span class="vlab">{lab}</span></div>').format(
                val=fmt(v) if v else '—', h=h, lab=lab)
        out += '<div class="chart-box mini"><div class="mini-title">{t}</div><div class="vchart">{c}</div></div>'.format(
            t=esc(titulo), c=cols)
    return '<div class="minis">' + out + '</div>'


# ---------------------------------------------------------------------------
# DÓNDE ESCALAR (agregado 25/11). Señales con reglas fijas, sin texto interpretativo.
# ---------------------------------------------------------------------------
G_PERDIDO_MIN = 10.0        # % impresiones perdidas por presupuesto para considerar "limitada"
M_FREQ_VIGILAR = 2.5        # frecuencia del mes desde la que se vigila saturación
M_FREQ_SATURA = 3.0         # frecuencia del mes desde la que se considera saturándose
M_CPL_ALTO = 1.3            # CPL > 1,3x promedio = costo alto

ESCALA_BADGE = {'Margen para escalar': 'ok', 'Estable': 'nometa', 'Limitada, pero cara': 'warn',
                'Costo alto': 'warn', 'Vigilar frecuencia': 'warn', 'Saturándose': 'bad',
                'Sin conversiones': 'bad', 'Sin dato': 'nodata'}


def escala_badge(label):
    return '<span class="badge {c}">{l}</span>'.format(c=ESCALA_BADGE.get(label, 'nometa'), l=esc(label))


def render_escala_google(google_rows, google_unavailable, mes_cerrado=False):
    if google_unavailable or not google_rows:
        return '<tr><td colspan="5">Google Ads no disponible en este snapshot.</td></tr>'
    tot_g = sum(r['gasto'] for r in google_rows)
    tot_c = sum(r['conversiones'] for r in google_rows)
    prom = (tot_g / tot_c) if tot_c else None
    tr = ''
    for r in sorted(google_visibles(google_rows, mes_cerrado), key=lambda r: (r['cpa'] is None, r['cpa'] or 0)):
        perd = r.get('perdido_presupuesto')
        if r['cpa'] is None:
            label = 'Sin conversiones'
        elif perd is None:
            label = 'Sin dato'
        elif perd >= G_PERDIDO_MIN and prom and r['cpa'] <= prom:
            label = 'Margen para escalar'
        elif perd >= G_PERDIDO_MIN:
            label = 'Limitada, pero cara'
        else:
            label = 'Estable'
        tr += ('<tr><td>{n}</td><td class="num">{g}</td><td class="num">{cpa}</td><td class="num">{p}</td>'
               '<td>{b}</td></tr>').format(n=esc(r['campana']), g=money(r['gasto']),
                                          cpa=money(r['cpa']) if r['cpa'] is not None else '—',
                                          p=pct(perd, 0) if perd is not None else '—', b=escala_badge(label))
    tr += ('<tr style="font-weight:600"><td>Promedio de la cuenta</td><td class="num">{g}</td>'
           '<td class="num">{p}</td><td></td><td></td></tr>').format(g=money(tot_g), p=money(prom) if prom else '—')
    return tr


MARCA_ALIAS = {'vw': ['volkswagen', 'vw'], 'gwm': ['haval', 'gwm']}


def _norm(t):
    import unicodedata
    return ''.join(c for c in unicodedata.normalize('NFD', (t or '').lower()) if unicodedata.category(c) != 'Mn')


def leads_sheet_por_marca(excel_rows_raw, marcas_values):
    """{marca_normalizada: leads Meta Formulario del sheet} sumando los concesionarios de cada marca
    (relación concesionario → marca de la pestaña "Inversion Oportunidades", columnas I:K)."""
    if not marcas_values:
        return {}
    marca_de = {}
    for r in marcas_values[1:]:
        if len(r) >= 2 and r[0].strip() and r[1].strip():
            marca_de[r[0].strip()] = _norm(r[1].strip())
    out = {}
    for r in excel_rows_raw[4:]:
        if not r or not r[0] or r[0] == 'TOTAL':
            continue
        m = marca_de.get(r[0].strip())
        if not m:
            continue
        leads = parse_num(r[34] if len(r) > 34 else None) or 0
        out[m] = out.get(m, 0) + leads
    return out


def marca_de_conjunto(nombre, marcas):
    n = _norm(nombre)
    for m in sorted(marcas, key=len, reverse=True):
        for alias in MARCA_ALIAS.get(m, [m]):
            if alias and alias in n:
                return m
    return None


def render_escala_meta(adsets_raw, sheet_marca=None):
    rows = []
    for e in adsets_raw or []:
        if e.get('effective_status') != 'ACTIVE':
            continue
        spend = float((e.get('amount_spent') or {}).get('value') or 0)
        if not spend:
            continue
        res = e.get('results') or {}
        leads = float(res['values'][0]['value']) if res.get('values') else 0.0
        try:
            freq = float(e.get('frequency'))
        except (TypeError, ValueError):
            freq = None
        fuente = 'meta'
        if sheet_marca:
            m = marca_de_conjunto(e.get('name', ''), sheet_marca.keys())
            if m is not None:
                leads, fuente = float(sheet_marca[m]), 'sheet'
        rows.append({'nombre': e.get('name', ''), 'gasto': spend, 'leads': leads, 'fuente': fuente,
                     'cpl': (spend / leads) if leads else None, 'freq': freq})
    if not rows:
        return '<tr><td colspan="6">Sin datos de conjuntos de anuncios de Meta Formulario Por Marca en este snapshot.</td></tr>'
    tot_g = sum(r['gasto'] for r in rows)
    tot_l = sum(r['leads'] for r in rows)
    prom = (tot_g / tot_l) if tot_l else None
    tr = ''
    for r in sorted(rows, key=lambda r: (r['cpl'] is None, r['cpl'] or 0)):
        if r['cpl'] is None:
            label = 'Sin conversiones'
        elif r['freq'] is not None and r['freq'] >= M_FREQ_SATURA:
            label = 'Saturándose'
        elif prom and r['cpl'] > prom * M_CPL_ALTO:
            label = 'Costo alto'
        elif r['freq'] is not None and r['freq'] >= M_FREQ_VIGILAR:
            label = 'Vigilar frecuencia'
        elif prom and r['cpl'] <= prom:
            label = 'Margen para escalar'
        else:
            label = 'Estable'
        tr += ('<tr><td>{n}</td><td class="num">{g}</td><td class="num">{l}</td><td class="num">{c}</td>'
               '<td class="num">{f}</td><td>{b}</td></tr>').format(
            n=esc(r['nombre']), g=money(r['gasto']), l=num(r['leads']) + ('' if r['fuente'] == 'sheet' else ' (Meta)'),
            c=money(r['cpl']) if r['cpl'] is not None else '—',
            f=(f"{r['freq']:.1f}".replace('.', ',')) if r['freq'] is not None else '—', b=escala_badge(label))
    tr += ('<tr style="font-weight:600"><td>Promedio Formulario Por Marca</td><td class="num">{g}</td>'
           '<td class="num">{l}</td><td class="num">{c}</td><td></td><td></td></tr>').format(
        g=money(tot_g), l=num(tot_l), c=money(prom) if prom else '—')
    return tr


# ---------------------------------------------------------------------------
# CREATIVIDADES Y TRÁFICO PAGO A LA WEB (agregado 27/11, pedido de Agustín).
# Datos a nivel anuncio de Meta (meta_ads.json). El sheet de Lu no registra de qué
# anuncio viene cada lead, así que acá los leads son los que reporta Meta.
# ---------------------------------------------------------------------------
CREA_ALTO = 1.3     # CPL > 1,3x el promedio de la campaña = "Costo alto"


def _ad_rows(meta_ads_raw):
    out = []
    for e in meta_ads_raw or []:
        camp = e.get('campaign_name') or ''
        if camp in EXCLUDED_CAMPAIGN_NAMES:
            continue
        spend = float((e.get('amount_spent') or {}).get('value') or 0)
        if not spend:
            continue
        res = e.get('results') or {}
        if res.get('values'):
            n = float(res['values'][0]['value'])
        elif res.get('value') not in (None, 'Not available'):
            try:
                n = float(res['value'])
            except (TypeError, ValueError):
                n = 0.0
        else:
            n = 0.0
        ind = res.get('indicator') or ''
        if 'leadgen' in ind or 'fb_pixel_lead' in ind:
            tipo = 'leads'
        elif 'brum_unidad_whatsapp' in ind:
            tipo = 'clics_whatsapp'
        elif 'messaging_conversation_started' in ind:
            tipo = 'conversaciones'
        elif 'landing_page_view' in ind:
            tipo = 'vistas_landing'
        elif ind == 'profile_visit_view':
            tipo = 'visitas_perfil'
        else:
            tipo = 'otro'

        def _i(k):
            try:
                return float(e.get(k)) if e.get(k) not in (None, '') else 0.0
            except (TypeError, ValueError):
                return 0.0
        out.append({'campana': camp, 'conjunto': e.get('adset_name') or '', 'anuncio': e.get('name') or '',
                    'estado': e.get('effective_status') or '', 'gasto': spend, 'resultado': n, 'tipo': tipo,
                    'costo': (spend / n) if n else None, 'clics': _i('link_click'), 'landing': _i('landing_page_view'),
                    'en_meta': ('leadgen' in ind) or ('messaging' in ind) or ind == 'profile_visit_view'})
    return out


def render_creatividades(meta_ads_raw):
    ads = _ad_rows(meta_ads_raw)
    if not ads:
        return '<tr><td colspan="7">Sin datos de anuncios de Meta en este snapshot.</td></tr>'
    por_camp = {}
    for a in ads:
        por_camp.setdefault(a['campana'], []).append(a)
    orden = sorted(por_camp, key=lambda c: (c != 'Meta Formulario Por Marca', -sum(x['gasto'] for x in por_camp[c])))
    tr = ''
    for camp in orden:
        filas = por_camp[camp]
        g = sum(x['gasto'] for x in filas)
        n = sum(x['resultado'] for x in filas)
        prom = (g / n) if n else None
        tipo = filas[0]['tipo']
        tr += ('<tr class="group-row"><td colspan="2">{c}</td><td class="num">{g}</td><td>{t}</td>'
               '<td class="num">{n}</td><td class="num">{p}</td><td></td></tr>').format(
            c=esc(camp), g=money(g), t=esc(RESULTADO_LABELS.get(tipo, 'Otro resultado')), n=num(n),
            p=('prom. ' + money(prom)) if prom else '—')
        for a in sorted(filas, key=lambda x: (x['costo'] is None, x['costo'] or 0)):
            if a['costo'] is None:
                label = 'Sin resultados'
            elif prom and a['costo'] > prom * CREA_ALTO:
                label = 'Costo alto'
            elif prom and a['costo'] <= prom:
                label = 'Mejor que el promedio'
            else:
                label = 'En el promedio'
            cls = {'Sin resultados': 'bad', 'Costo alto': 'warn', 'Mejor que el promedio': 'ok'}.get(label, 'nometa')
            activo = '' if a['estado'] == 'ACTIVE' else ' <span class="ref">(pausado)</span>'
            tr += ('<tr><td class="wrap">{conj}</td><td class="wrap">{an}{act}</td><td class="num">{g}</td>'
                   '<td class="ref">{t}</td><td class="num">{n}</td><td class="num">{c}</td>'
                   '<td><span class="badge {cls}">{l}</span></td></tr>').format(
                conj=esc(a['conjunto']), an=esc(a['anuncio']), act=activo, g=money(a['gasto']),
                t=esc(RESULTADO_LABELS.get(a['tipo'], 'Otro resultado')), n=num(a['resultado']),
                c=money(a['costo']) if a['costo'] else '—', cls=cls, l=label)
    return tr


def render_trafico_web(meta_ads_raw, google_raw, mes_cerrado=False):
    ads = _ad_rows(meta_ads_raw)
    # 04/12 (Agos): solo campañas activas con gasto. En Meta, activa = algún anuncio activo.
    if not mes_cerrado:
        activas = {a['campana'] for a in ads if a['estado'] == 'ACTIVE'}
        ads = [a for a in ads if a['campana'] in activas]
    tr = ''
    por_camp = {}
    for a in ads:
        d = por_camp.setdefault(a['campana'], {'gasto': 0.0, 'clics': 0.0, 'landing': 0.0, 'web': False})
        d['web'] = d['web'] or not a['en_meta']
        d['gasto'] += a['gasto']
        d['clics'] += a['clics']
        d['landing'] += a['landing']
    tot_c = tot_l = 0.0
    for camp, d in sorted(por_camp.items(), key=lambda kv: -kv[1]['landing']):
        if not d['clics'] and not d['landing']:
            continue
        tot_c += d['clics']
        tot_l += d['landing']
        tr += ('<tr><td>Meta</td><td>{c}</td><td class="num">{cl}</td><td class="num">{l}</td>'
               '<td class="num">{cpv}</td></tr>').format(
            c=esc(camp), cl=num(d['clics']), l=num(d['landing']),
            cpv=(money(d['gasto'] / d['landing']) if d['landing'] else '—') if d['web']
            else '<span class="ref">— (el objetivo es dentro de Meta)</span>')
    if not google_raw.get('unavailable'):
        vis = {r['campana'] for r in google_visibles(build_google_rows(google_raw), mes_cerrado)}
        for c in sorted(google_raw.get('by_campaign', []), key=lambda c: -(c.get('clicks') or 0)):
            if c.get('clicks') is None or c['name'] not in vis:
                continue
            tr += ('<tr><td>Google</td><td>{n}</td><td class="num">{cl}</td><td class="num ref">—</td>'
                   '<td class="num">{cpc}</td></tr>').format(
                n=esc(c['name']), cl=num(c['clicks']),
                cpc=(money(c['spend'] / c['clicks']) + ' por clic') if c.get('clicks') else '—')
    if not tr:
        return '<tr><td colspan="5">Sin datos de tráfico pago en este snapshot.</td></tr>'
    tr += ('<tr style="font-weight:600"><td>Meta</td><td>Total Meta</td><td class="num">{c}</td>'
           '<td class="num">{l}</td><td></td></tr>').format(c=num(tot_c), l=num(tot_l))
    return tr


def history_week_ago(history, today):
    """Entrada de hace ~7 días (6 a 8), del mismo mes. Prefiere exactamente 7."""
    best = None
    for h in history:
        try:
            d = datetime.date.fromisoformat(h['fecha'])
        except (KeyError, ValueError):
            continue
        diff = (today - d).days
        if 6 <= diff <= 8 and d.month == today.month and d.year == today.year:
            if best is None or abs(diff - 7) < abs(best[0] - 7):
                best = (diff, h)
    return best[1] if best else None


def money_m(v):
    if v is None:
        return '—'
    if abs(v) >= 1_000_000:
        return '$' + f'{v / 1_000_000:.1f}'.replace('.', ',') + 'M'
    return money(v)


def calc_signals(excel_rows, summary, google_raw, resumen_values, presupuesto, now, ritmo_dias=(None, None)):
    total = next((r for r in excel_rows if r['marca'] == 'TOTAL'), None) or {}
    sig = {}

    # 1 · Proyección de leads vs objetivo
    proy_pct = summary['proyeccion_pct']
    con_obj = [r for r in excel_rows if r['marca'] != 'TOTAL' and (r.get('objetivo_mes') or 0) > 0]
    atrasados = [r for r in con_obj if ((r.get('proyectado_fin_mes') or 0) / r['objetivo_mes'] * 100) < ATRASADO_PCT]
    if proy_pct is None:
        estado = 'nodata'
    elif proy_pct >= PROY_VERDE:
        estado = 'ok'
    elif proy_pct >= PROY_AMARILLO:
        estado = 'warn'
    else:
        estado = 'bad'
    sig['proy'] = {
        'valor': proy_pct, 'estado': estado,
        'contexto': '{} de {} concesionarios con objetivo proyectan menos del {}% de su meta'.format(
            len(atrasados), len(con_obj), int(ATRASADO_PCT)) if con_obj else '',
    }
    sig['proy']['detalle'] = '{} leads proyectados a fin de mes, objetivo {}'.format(
        num(summary['proyeccion_fin_mes']), num(summary['objetivo_mes'])) if proy_pct is not None else 'Sin datos del Excel de Lu'

    # 2 · Costo por lead de la pauta vs mes anterior (pestaña Resumen de Lu)
    cur = resumen_total_paid(resumen_values, now.month - 1)
    prev_idx = (now.month - 2) % 12
    prev = resumen_total_paid(resumen_values, prev_idx)
    cpl = cur['cpl'] if cur else None
    var = ((cpl / prev['cpl'] - 1) * 100) if (cpl is not None and prev and prev['cpl']) else None
    if cpl is None:
        estado = 'nodata'
    elif var is None:
        estado = 'nometa'
    elif var <= 0:
        estado = 'ok'
    elif var <= CPL_AMARILLO_MAX:
        estado = 'warn'
    else:
        estado = 'bad'
    if cpl is None:
        det = 'No se encontró el bloque del mes en la pestaña Resumen del Excel de Lu'
    elif prev:
        det ='{} vs. {} ({})'.format(('+' if var > 0 else '') + pct(var, 0), MESES[prev_idx].lower(), money(prev['cpl']))
    else:
        det = 'Sin dato del mes anterior para comparar'
    sig['cpl'] = {
        'valor': cpl, 'estado': estado, 'detalle': det,
        'contexto': '{} leads pagos · inversión {}'.format(num(cur['leads']), money_m(cur['inv'])) if cur else '',
    }

    # 3 · Ritmo de gasto vs presupuesto del mes
    dias = summary['dias_totales']
    gasto_proy = None
    if not google_raw.get('unavailable'):
        meta_proj = summary['gasto_meta'] / now.day * dias
        g_day = now.day
        try:
            asof = datetime.date.fromisoformat(google_raw.get('as_of', ''))
            if asof.year == now.year and asof.month == now.month:
                g_day = asof.day
        except ValueError:
            pass
        gasto_proy = meta_proj + summary['gasto_google'] / g_day * dias
    pres = presupuesto_mes(presupuesto, now, 'total')
    gasto_pct = (gasto_proy / pres * 100) if (gasto_proy is not None and pres) else None
    if gasto_proy is None:
        estado, det = 'nodata', 'Google Ads no disponible hoy: no se puede proyectar el gasto total'
    elif gasto_pct is None:
        estado, det = 'nodata', 'Falta el presupuesto del mes para comparar'
    else:
        lo, hi = GASTO_VERDE
        alo, ahi = GASTO_AMARILLO
        estado = 'ok' if lo <= gasto_pct <= hi else ('warn' if alo <= gasto_pct <= ahi else 'bad')
        det = '{} del presupuesto ({})'.format(pct(gasto_pct, 0), money_m(pres))
    sig['gasto'] = {
        'valor': gasto_proy, 'pct': gasto_pct, 'estado': estado, 'detalle': det,
        'contexto': 'Gasto real Meta + Google al día {} de {}, proyectado a fin de mes'.format(now.day, dias),
    }

    # 4 · Presupuesto extra estimado para cumplir el objetivo (sobre la proyección)
    objetivo = summary['objetivo_mes']
    proyectado = summary['proyeccion_fin_mes']
    if objetivo is None or proyectado is None or cpl is None:
        sig['extra'] = {'valor': None, 'estado': 'nodata', 'detalle': 'Falta la proyección o el costo por lead',
                        'contexto': ''}
    else:
        faltan = objetivo - proyectado
        if faltan <= 0:
            sig['extra'] = {'valor': 0.0, 'estado': 'ok', 'texto': 'No hace falta',
                            'detalle': 'La proyección ya supera el objetivo por {} leads'.format(num(-faltan)),
                            'contexto': 'Estimado sobre la proyección del Excel de Lu.'}
        else:
            sig['extra'] = {
                'valor': faltan * cpl, 'estado': sig['proy']['estado'],
                'detalle': 'Faltan {} leads (proyectado {} vs. objetivo {}) × {} por lead'.format(
                    num(faltan), num(proyectado), num(objetivo), money(cpl)),
                'contexto': 'Estimado: supone que los leads extra cuestan lo mismo que los actuales. Al subir la inversión el costo por lead suele subir, así que es un piso.',
            }

    # 5 · Ritmo diario de leads: actual vs. necesario para llegar al objetivo
    leads = summary['leads_totales']
    d_trans, d_rest = ritmo_dias
    if leads is None or objetivo is None or not d_trans:
        sig['ritmo'] = {'valor': None, 'estado': 'nodata', 'detalle': 'Sin datos de leads del Excel de Lu', 'contexto': ''}
    else:
        actual = leads / d_trans
        if d_rest and d_rest > 0:
            necesario = max(objetivo - leads, 0) / d_rest
            det = 'Harían falta {} por día en los {} días que quedan'.format(num(necesario), d_rest)
        else:
            det = 'Último día del mes'
        sig['ritmo'] = {'valor': actual, 'estado': sig['proy']['estado'], 'detalle': det,
                        'contexto': '{} leads reales en {} días (Excel de Lu)'.format(num(leads), d_trans)}
    return sig


ESTADO_LABELS = {'ok': 'Cumple', 'warn': 'Atención', 'bad': 'No cumple',
                 'nodata': 'Sin dato', 'nometa': 'Sin comparación'}


def render_signals(sig, week_ago):
    def delta(key, fmt, higher_is_good):
        if not week_ago or week_ago.get(key) is None or sig_val(key) is None:
            return '<span class="sig-delta">Hace una semana: —</span>'
        now_v, old_v = sig_val(key), week_ago[key]
        if abs(now_v - old_v) < 1e-9:
            arrow, cls = '=', ''
        else:
            up = now_v > old_v
            arrow = '↑' if up else '↓'
            cls = '' if higher_is_good is None else ('good' if up == higher_is_good else 'bad')
        return '<span class="sig-delta {cls}">{a} hace una semana: {v}</span>'.format(cls=cls, a=arrow, v=fmt(old_v))

    def sig_val(key):
        return {'proy_pct': sig['proy']['valor'], 'cpl_pauta': sig['cpl']['valor'],
                'gasto_proy': sig['gasto']['valor'], 'extra': sig['extra']['valor'],
                'ritmo': sig['ritmo']['valor']}[key]

    cards = [
        # 01/12: la tarjeta de objetivo de leads vive en la pestaña Comercial; acá queda la barra de avance.
        ('¿El lead pago está caro o barato?', money(sig['cpl']['valor']) if sig['cpl']['valor'] is not None else '—',
         'costo por lead de la pauta', sig['cpl'], delta('cpl_pauta', money, False)),
        ('¿Vamos bien de ritmo de gasto?', money_m(sig['gasto']['valor']),
         'gasto proyectado a fin de mes', sig['gasto'], delta('gasto_proy', money_m, None)),
        ('Presupuesto extra para cumplir el objetivo · estimado',
         sig['extra'].get('texto') or money_m(sig['extra']['valor']),
         'más en el mes' if not sig['extra'].get('texto') and sig['extra']['valor'] else '',
         sig['extra'], delta('extra', money_m, False)),
        ('¿A qué ritmo entran los leads?', num(sig['ritmo']['valor']) if sig['ritmo']['valor'] is not None else '—',
         'leads por día', sig['ritmo'], delta('ritmo', num, True)),
    ]
    out = ''
    for titulo, valor, unidad, s, d in cards:
        out += (
            '<div class="sig-card {estado}"><div class="sig-head"><span class="sig-title">{titulo}</span>'
            '<span class="badge {estado}">{label}</span></div>'
            '<div class="sig-value">{valor} <span class="sig-unit">{unidad}</span></div>'
            '<div class="sig-detail">{detalle}</div>{delta}'
            '<div class="sig-context">{contexto}</div></div>'
        ).format(estado=s['estado'], titulo=esc(titulo), label=ESTADO_LABELS[s['estado']], valor=esc(valor),
                 unidad=esc(unidad), detalle=esc(s['detalle']), delta=d, contexto=esc(s.get('contexto', '')))
    return out


def presupuesto_mes(presupuesto, now, clave):
    """presupuesto.json admite {"YYYY-MM": monto_total} o {"YYYY-MM": {"total","google","meta"}}."""
    v = (presupuesto or {}).get(now.strftime('%Y-%m'))
    if isinstance(v, dict):
        return v.get(clave)
    return v if clave == 'total' else None


# ---------------------------------------------------------------------------
# ALERTAS DE ENTREGA (agregado 25/11). Consumo diario de los últimos dos días
# contra el presupuesto diario de cada plataforma.
# ---------------------------------------------------------------------------
ENTREGA_BAJA_PCT = 50.0      # 2 días seguidos con consumo <= 50% del diario => "Consumo bajo"
ENTREGA_NULA_PCT = 5.0       # 2 días seguidos con consumo <= 5% del diario  => "Sin entrega"


def _clasificar_entrega(plataforma, dias, diario_pres):
    """dias: lista [(fecha_iso, gasto)] de los dos últimos días completos, en orden."""
    if len(dias) < 2:
        return None, None
    txt_dias = ' · '.join('{} {}'.format(d[8:10] + '/' + d[5:7], money(g)) for d, g in dias)
    if not diario_pres:
        return None, '{}: {} (sin presupuesto diario para comparar)'.format(plataforma, txt_dias)
    pcts = [g / diario_pres * 100 for _, g in dias]
    linea = '{}: {} · presupuesto diario {} ({})'.format(
        plataforma, txt_dias, money(diario_pres), ' / '.join(pct(x, 0) for x in pcts))
    if all(x <= ENTREGA_NULA_PCT for x in pcts):
        return ('bad', '{} sin entrega: dos días seguidos prácticamente sin gasto ({}). Revisar saldo, pagos, campañas pausadas o anuncios rechazados.'.format(plataforma, txt_dias)), linea
    if all(x <= ENTREGA_BAJA_PCT for x in pcts):
        return ('warn', '{}: consumo bajo dos días seguidos ({}), 50% o menos del presupuesto diario de {}.'.format(plataforma, txt_dias, money(diario_pres))), linea
    return None, linea


def calc_entrega(meta_daily_raw, history, google_raw, presupuesto, now, dias_mes):
    alertas, lineas = [], []
    hoy = now.date()
    # Meta: gasto diario por campaña (sin BYD terminal), últimos 2 días completos
    por_dia = {}
    for e in meta_daily_raw or []:
        if e.get('name') in EXCLUDED_CAMPAIGN_NAMES:
            continue
        d = e.get('date_start')
        try:
            if not d or datetime.date.fromisoformat(d) >= hoy:
                continue
        except ValueError:
            continue
        por_dia[d] = por_dia.get(d, 0.0) + float((e.get('amount_spent') or {}).get('value') or 0)
    pres_meta = presupuesto_mes(presupuesto, now, 'meta')
    diario_meta = (pres_meta / dias_mes) if pres_meta else None
    if por_dia:
        ult = sorted(por_dia.items())[-2:]
        a, l = _clasificar_entrega('Meta', ult, diario_meta)
        if a:
            alertas.append(a)
        if l:
            lineas.append(l)
    # Google: diferencias del acumulado entre días consecutivos (history.json)
    if not google_raw.get('unavailable') and google_raw.get('as_of'):
        acum = {}
        for h in history:
            if h.get('google_as_of') and h.get('google_acum') is not None:
                acum[h['google_as_of']] = h['google_acum']
        acum[google_raw['as_of']] = sum(float(c.get('spend') or 0) for c in google_raw.get('by_campaign', []))
        try:
            d0 = datetime.date.fromisoformat(google_raw['as_of'])
        except ValueError:
            d0 = None
        pres_g = presupuesto_mes(presupuesto, now, 'google')
        diario_g = (pres_g / dias_mes) if pres_g else None
        if d0:
            ks = [(d0 - datetime.timedelta(days=i)).isoformat() for i in range(3)]
            if all(k in acum for k in ks) and all(datetime.date.fromisoformat(k).month == d0.month for k in ks):
                dias = [(ks[1], acum[ks[1]] - acum[ks[2]]), (ks[0], acum[ks[0]] - acum[ks[1]])]
                a, l = _clasificar_entrega('Google', dias, diario_g)
                if a:
                    alertas.append(a)
                if l:
                    lineas.append(l)
            else:
                lineas.append('Google: hacen falta datos de tres días seguidos del reporte de Looker Studio para medir el consumo diario.')
    return alertas, lineas


def render_entrega(alertas, lineas):
    if not alertas and not lineas:
        return ''
    out = ''
    for nivel, texto in alertas:
        out += '<div class="entrega-alerta {n}">⚠️ {t}</div>'.format(n=nivel, t=esc(texto))
    if lineas:
        estado = '' if alertas else '<span class="badge ok">Entrega normal</span> '
        out += '<div class="entrega-lineas">{e}<b>Consumo diario (últimos dos días):</b><br>{l}</div>'.format(
            e=estado, l='<br>'.join(esc(x) for x in lineas))
    return '<section id="entrega">' + out + '</section>'


def update_history(history, sig, today, extra=None):
    entry = {'fecha': today.isoformat(), 'proy_pct': sig['proy']['valor'],
             'cpl_pauta': sig['cpl']['valor'], 'gasto_proy': sig['gasto']['valor'],
             'extra': sig['extra']['valor'], 'ritmo': sig['ritmo']['valor']}
    entry.update(extra or {})
    history = [h for h in history if h.get('fecha') != entry['fecha']] + [entry]
    history.sort(key=lambda h: h.get('fecha', ''))
    return history[-120:]


# ---------------------------------------------------------------------------
# COMPARACIÓN CONTRA EL MISMO PERÍODO DEL MES ANTERIOR (agregado 03/12, pedido de Agos).
# Día 1 a N del mes en curso contra día 1 a N del mes anterior. Meta sale de la API
# (meta_prev.json); Google y leads del Excel salen del valor guardado en history.json el
# mismo día del mes anterior. Sin ese valor guardado, la fila muestra "sin dato".
# ---------------------------------------------------------------------------
def _mes_anterior(d):
    ult = d.replace(day=1) - datetime.timedelta(days=1)
    return ult.replace(day=min(d.day, ult.day)), ult.day


def _hist_mes_dato(h):
    """Mes de los datos de una entrada de history. Las entradas viejas sin 'mes_dato'
    solo se aceptan si son anteriores al 01/12/2026 (antes existía el modo cierre)."""
    if h.get('mes_dato'):
        return h['mes_dato']
    f = h.get('fecha') or ''
    return f[:7] if f and f < '2026-12-01' else None


def _hist_dia(history, fecha):
    iso = fecha.isoformat()
    return next((h for h in history if h.get('fecha') == iso and _hist_mes_dato(h) == iso[:7]), None)


def _meta_leads(meta_rows):
    return sum((r['resultado'] or 0) for r in meta_rows if r['resultado_tipo'] == 'leads')


def calc_comparativo(meta_rows, meta_prev_raw, history, summary, google_unavailable, now):
    prev_dia, _ = _mes_anterior(now.date() if hasattr(now, 'date') else now)
    h_prev = _hist_dia(history, prev_dia)
    filas = []
    prev_rows = None
    if meta_prev_raw:
        prev_rows = build_meta_rows([dict(e, effective_status='ACTIVE') for e in meta_prev_raw])
        prev_rows = [r for r in prev_rows if r['campana'] not in EXCLUDED_CAMPAIGN_NAMES]
    m_g, m_l = summary['gasto_meta'], _meta_leads(meta_rows)
    p_g = sum(r['gasto'] for r in prev_rows) if prev_rows is not None else None
    p_l = _meta_leads(prev_rows) if prev_rows is not None else None
    filas.append(('Gasto Meta Ads', m_g, p_g, money, None, 'API de Meta'))
    filas.append(('Leads Meta Ads (según Meta)', m_l, p_l, num, True, 'API de Meta'))
    filas.append(('Costo por lead Meta Ads (según Meta)', (m_g / m_l) if m_l else None,
                  (p_g / p_l) if p_l else None, money, False, 'API de Meta'))
    g_prev = h_prev.get('google_acum') if h_prev else None
    filas.append(('Gasto Google Ads', None if google_unavailable else summary['gasto_google'], g_prev, money, None,
                  'guardado el ' + prev_dia.strftime('%d/%m')))
    filas.append(('Leads reales (Excel de Lu)', summary['leads_totales'], h_prev.get('leads') if h_prev else None,
                  num, True, 'guardado el ' + prev_dia.strftime('%d/%m')))
    return filas, prev_dia


def render_comparativo(filas, prev_dia, now):
    tr = ''
    for nombre, act, ant, fmt, mas_es_mejor, fuente in filas:
        if act is None or ant is None or not ant:
            var = '<span class="cmp sin">sin dato del mes anterior</span>'
        else:
            d = (act - ant) / ant * 100
            if abs(d) < 0.5:
                var = '<span class="cmp">= igual</span>'
            else:
                sube = d > 0
                cls = '' if mas_es_mejor is None else ('good' if sube == mas_es_mejor else 'bad')
                var = '<span class="cmp {c}">{a} {p}</span>'.format(
                    c=cls, a='▲' if sube else '▼', p=pct(abs(d), 0))
        tr += ('<tr><td>{n}</td><td class="num">{a}</td><td class="num">{b}</td><td class="num">{v}</td>'
               '<td class="ref">{f}</td></tr>').format(
            n=esc(nombre), a=fmt(act) if act is not None else '—', b=fmt(ant) if ant is not None else '—',
            v=var, f=esc(fuente))
    return (
        '<section id="comparativo"><h2>Contra el mismo período del mes anterior</h2>'
        '<p class="section-note">Del 01 al {d:02d}/{m:02d} contra del 01 al {pd:02d}/{pm:02d}. Verde = mejor, rojo = peor; '
        'el gasto va sin color porque subir o bajar no es bueno ni malo por sí solo. Google y leads del Excel '
        'se comparan contra lo que el tablero guardó ese día del mes anterior: si ese día no hay dato guardado, '
        'la fila dice "sin dato".</p><div class="dash-table-wrap"><table class="pulso-table"><thead><tr>'
        '<th>Indicador</th><th class="num">Este mes</th><th class="num">Mes anterior</th><th class="num">Variación</th>'
        '<th>Fuente del mes anterior</th></tr></thead><tbody>{tr}</tbody></table></div></section>'
    ).format(d=now.day, m=now.month, pd=prev_dia.day, pm=prev_dia.month, tr=tr)


# ---------------------------------------------------------------------------
# EVOLUCIÓN MES A MES (agregado 03/12): todos los meses cerrados de la pestaña Resumen,
# fila Total Paid, con flecha contra el mes anterior.
# ---------------------------------------------------------------------------
def render_evolucion(blocks):
    meses = []
    for idx, b in blocks.items():
        tp = (b or {}).get('total paid')
        if tp and tp.get('inv'):
            meses.append((MESES[idx].capitalize(), tp, b))
    if not meses:
        return '<p class="section-note">Sin datos en la pestaña Resumen del Excel de Lu.</p>'

    def flecha(act, ant, mas_es_mejor):
        if act is None or ant is None or not ant:
            return ''
        d = (act - ant) / ant * 100
        if abs(d) < 0.5:
            return ' <span class="cmp">=</span>'
        sube = d > 0
        cls = '' if mas_es_mejor is None else ('good' if sube == mas_es_mejor else 'bad')
        return ' <span class="cmp {c}">{a}{p}</span>'.format(c=cls, a='▲' if sube else '▼', p=pct(abs(d), 0))

    def met(tp):
        inv, leads, ventas = tp.get('inv'), tp.get('leads'), tp.get('ventas')
        return {'inv': inv, 'leads': leads, 'ventas': ventas,
                'cpl': (inv / leads) if inv and leads else None,
                'cpv': (inv / ventas) if inv and ventas else None,
                'conv': (ventas / leads * 100) if ventas is not None and leads else None}
    cols = [('inv', money, None), ('leads', num, True), ('cpl', money, False),
            ('ventas', num, True), ('cpv', money, False), ('conv', lambda v: pct(v, 2), True)]
    tr, prev = '', None
    for nombre, tp, _ in meses:
        m = met(tp)
        celdas = ''
        for k, fmt, mejor in cols:
            v = m[k]
            celdas += '<td class="num">{v}{f}</td>'.format(
                v=fmt(v) if v is not None else '—', f=flecha(v, prev[k] if prev else None, mejor))
        tr += '<tr><td>{n}</td>{c}</tr>'.format(n=esc(nombre), c=celdas)
        prev = m
    tabla = ('<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Mes</th>'
             '<th class="num">Inversión pauta</th><th class="num">Leads pauta</th><th class="num">Costo por lead</th>'
             '<th class="num">Ventas pauta</th><th class="num">Costo por venta</th>'
             '<th class="num">Conversión a venta</th></tr></thead><tbody>' + tr + '</tbody></table></div>')

    # Costo por lead por canal, últimos 6 meses (7 leídos para tener la flecha del primero)
    canal_tr = ''
    ult = meses[-7:]
    for key, nombre in CANALES_PAGOS:
        celdas, ant, hay = '', None, False
        for i, (_, _, b) in enumerate(ult):
            c = (b or {}).get(key)
            v = (c['inv'] / c['leads']) if c and c.get('inv') and c.get('leads') else None
            if i == 0 and len(ult) == 7:
                ant = v
                continue
            hay = hay or v is not None
            celdas += '<td class="num">{v}{f}</td>'.format(v=money(v) if v is not None else '—', f=flecha(v, ant, False))
            ant = v
        if hay:
            canal_tr += '<tr><td>{n}</td>{c}</tr>'.format(n=esc(nombre), c=celdas)
    canal = ''
    if canal_tr:
        canal = ('<h3 class="sub">Costo por lead por canal</h3><div class="dash-table-wrap"><table class="pulso-table">'
                 '<thead><tr><th>Canal</th>' + ''.join('<th class="num">{}</th>'.format(esc(n[:3])) for n, _, _ in ult[-6:])
                 + '</tr></thead><tbody>' + canal_tr + '</tbody></table></div>')
    return tabla + canal


ARCHIVO_DIR = 'archivo'


def selector_mes_html():
    """Selector de mes. Lee archivo/meses.json en el navegador, así las fotos viejas
    también ven los meses que se archiven después."""
    return r"""<div class="mes-sel-wrap" id="mes-sel-wrap" hidden>
      <label for="mes-sel">Ver mes:</label>
      <select id="mes-sel"></select>
    </div>
    <script>
    (function () {
      var NOMBRES = ['Enero','Febrero','Marzo','Abril','Mayo','Junio','Julio','Agosto','Septiembre','Octubre','Noviembre','Diciembre'];
      var enArchivo = location.pathname.indexOf('/archivo/') !== -1;
      var base = enArchivo ? '' : 'archivo/';
      var actual = enArchivo ? '../pauta.html' : 'pauta.html';
      var m = location.pathname.match(/pauta-(\d{4}-\d{2})\.html/);
      var aqui = m ? m[1] : 'actual';
      function nombre(ym) { var p = ym.split('-'); return NOMBRES[parseInt(p[1], 10) - 1] + ' ' + p[0]; }
      fetch(base + 'meses.json', { cache: 'no-store' }).then(function (r) { return r.json(); }).then(function (d) {
        var sel = document.getElementById('mes-sel');
        var o = document.createElement('option');
        o.value = actual; o.textContent = (d.en_curso ? nombre(d.en_curso) + ' · ' : '') + 'último dato';
        if (aqui === 'actual') o.selected = true;
        sel.appendChild(o);
        (d.cerrados || []).slice().sort().reverse().forEach(function (ym) {
          var op = document.createElement('option');
          op.value = base + 'pauta-' + ym + '.html'; op.textContent = nombre(ym) + ' · cierre';
          if (aqui === ym) op.selected = true;
          sel.appendChild(op);
        });
        if (sel.options.length > 1) document.getElementById('mes-sel-wrap').hidden = false;
        sel.addEventListener('change', function () { location.href = sel.value; });
      }).catch(function () {});
    })();
    </script>"""


def escribir_archivo(html_archivo, now, en_curso):
    """Guarda la foto del mes en archivo/pauta-YYYY-MM.html y actualiza archivo/meses.json."""
    d = os.path.join(HERE, ARCHIVO_DIR)
    os.makedirs(d, exist_ok=True)
    if html_archivo is not None:
        with open(os.path.join(d, 'pauta-{}.html'.format(now.strftime('%Y-%m'))), 'w', encoding='utf-8') as f:
            f.write(html_archivo)
    meses = sorted(n[6:13] for n in os.listdir(d) if n.startswith('pauta-') and n.endswith('.html'))
    with open(os.path.join(d, 'meses.json'), 'w', encoding='utf-8') as f:
        json.dump({'en_curso': en_curso, 'cerrados': [m for m in meses if m != en_curso]}, f, ensure_ascii=False)


def main():
    meta_raw = load('meta_raw.json')
    google_raw = load('google_raw.json')
    excel_values = load('excel_values.json')

    meta_rows = build_meta_rows(meta_raw)
    meta_rows = [r for r in meta_rows if r['campana'] not in EXCLUDED_CAMPAIGN_NAMES]
    google_rows = build_google_rows(google_raw)
    excel_rows = build_excel_rows(excel_values)

    hoy_real = datetime.datetime.now()
    now = hoy_real
    # 01/12 (Agos): mientras el Excel de Lu siga en el mes anterior (sus "días transcurridos" son más
    # que el día de hoy), el tablero muestra el CIERRE de ese mes en vez de mezclar meses.
    try:
        dias_trans_excel = int(parse_num(excel_values[1][7]))
    except (IndexError, TypeError, ValueError):
        dias_trans_excel = None
    mes_cerrado = bool(dias_trans_excel and dias_trans_excel > hoy_real.day)
    if mes_cerrado:
        now = (hoy_real.replace(day=1, hour=23, minute=59, second=0, microsecond=0) - datetime.timedelta(days=1))
    summary = calc_account_summary(excel_rows, meta_rows, google_rows, now)
    gap_rows = calc_excel_gap(excel_rows, meta_rows, google_rows)
    dealer_rows = calc_dealer_cpl(excel_rows)
    alert_rows = calc_alerts(meta_rows, google_rows)
    channel_rows, channel_total = build_channel_rows(
        excel_values, resumen_blocks(load_optional('resumen_values.json', [])).get(now.month - 1))

    # 03/12: la planilla de Tomás trae "Actualizado" como D/M/AAAA; se pasa a AAAA-MM-DD.
    _asof = str(google_raw.get('as_of') or '')
    if '/' in _asof:
        try:
            _d, _m, _y = (int(x) for x in _asof.split()[0].split('/'))
            google_raw['as_of'] = datetime.date(_y, _m, _d).isoformat()
        except ValueError:
            pass
    google_unavailable = bool(google_raw.get('unavailable'))
    google_stale = (not google_unavailable) and google_raw.get('as_of') != now.strftime('%Y-%m-%d')

    resumen_values = merge_resumen(load_optional('resumen_values.json', []),
                                   load_optional('resumen_prev_values.json', []), now.month - 1)
    presupuesto =load_optional('presupuesto.json', {})
    history = load_optional('history.json', [])
    try:
        ritmo_dias = (int(parse_num(excel_values[1][7])), int(parse_num(excel_values[1][8])))
    except (IndexError, TypeError, ValueError):
        ritmo_dias = (now.day, summary['dias_totales'] - now.day)
    signals = calc_signals(excel_rows, summary, google_raw, resumen_values, presupuesto, now, ritmo_dias)
    blocks = resumen_blocks(resumen_values)
    cpv_rows, cpv_mes = render_costo_por_venta(blocks, now)
    escala_google = render_escala_google(google_rows, google_unavailable, mes_cerrado)
    meta_ads_raw = load_optional('meta_ads.json', [])
    creatividades_rows = render_creatividades(meta_ads_raw)
    trafico_rows = render_trafico_web(meta_ads_raw, google_raw, mes_cerrado)
    escala_meta = render_escala_meta(load_optional('meta_adsets.json', []),
                                     leads_sheet_por_marca(excel_values, load_optional('marcas_values.json', [])))
    historico_html = render_historico(blocks, now)
    signals_html = render_signals(signals, history_week_ago(history, hoy_real.date()))
    dias_mes_real = (datetime.date(hoy_real.year + (hoy_real.month == 12), hoy_real.month % 12 + 1, 1) - datetime.timedelta(days=1)).day
    entrega_alertas, entrega_lineas = calc_entrega(
        load_optional('meta_daily.json', []), history, google_raw, presupuesto, hoy_real, dias_mes_real)
    entrega_html = render_entrega(entrega_alertas, entrega_lineas)
    if mes_cerrado:
        comparativo_html = ''
    else:
        cmp_filas, cmp_prev = calc_comparativo(meta_rows, load_optional('meta_prev.json', []), history,
                                               summary, google_unavailable, now)
        comparativo_html = render_comparativo(cmp_filas, cmp_prev, now)
    evolucion_html = render_evolucion(blocks)
    history = update_history(history, signals, hoy_real.date(), {
        'meta_acum': summary['gasto_meta'],
        'google_acum': None if google_unavailable else summary['gasto_google'],
        'google_as_of': None if google_unavailable else google_raw.get('as_of'),
        'mes_dato': now.strftime('%Y-%m'),
        'leads': summary['leads_totales'],
        'meta_leads': _meta_leads(meta_rows),
    })
    with open(os.path.join(HERE, 'history.json'), 'w', encoding='utf-8') as f:
        json.dump(history, f, ensure_ascii=False, indent=1)

    total_xl = next((r for r in excel_values[4:] if r and r[0] == 'TOTAL'), None) or []
    def _xl(i):
        return parse_num(total_xl[i]) if i < len(total_xl) else None
    bucket_leads = {'formulario': _xl(34), 'oportunidades': _xl(27), 'filtrado': _xl(44)}

    def bucket_de(nombre):
        if nombre in FORMULARIO_NAMES:
            return 'formulario'
        if _es_oportunidades_real(nombre):
            return 'oportunidades'
        if nombre in FILTRADO_NAMES:
            return 'filtrado'
        return None
    bucket_count = {}
    for r in meta_rows:
        b = bucket_de(r['campana'])
        if b:
            bucket_count[b] = bucket_count.get(b, 0) + 1
    hay_compartidos = False

    meta_tr = ''
    grupos = [
        ('Campañas de leads', [r for r in meta_rows if r['objetivo'] == 'OUTCOME_LEADS']),
        ('Otras campañas (tráfico, interacción, mensajes)', [r for r in meta_rows if r['objetivo'] != 'OUTCOME_LEADS']),
    ]
    for titulo_grupo, filas in grupos:
        if not filas:
            continue
        meta_tr += ('<tr class="group-row"><td>{t}</td><td class="num">{g}</td>'
                    '<td colspan="5"></td></tr>').format(t=esc(titulo_grupo), g=money(sum(r['gasto'] for r in filas)))
        for r in sorted(filas, key=lambda r: -r['gasto']):
            b = bucket_de(r['campana'])
            reales = bucket_leads.get(b) if b else None
            if b and reales is not None and bucket_count.get(b, 0) > 1:
                hay_compartidos = True
                reales_txt, cpl_real_txt = num(reales) + '*', '—'
            elif b and reales is not None:
                reales_txt = num(reales)
                cpl_real_txt = money(r['gasto'] / reales) if reales else '—'
            else:
                reales_txt, cpl_real_txt = 'sin canal en el Excel', '—'
            meta_tr += (
                '<tr><td>{campana}</td><td class="num">{gasto}</td>'
                '<td class="num strong">{reales}</td><td class="num strong">{cpl_real}</td>'
                '<td class="ref">{rtipo}</td><td class="num ref">{resultado}</td><td class="num ref">{cpl}</td></tr>'
            ).format(
                campana=esc(r['campana']), gasto=money(r['gasto']),
                rtipo=esc(RESULTADO_LABELS.get(r['resultado_tipo'], 'Otro resultado')),
                resultado=num(r['resultado']) if r['resultado'] is not None else '—',
                cpl=money(r['cpl']) if r['cpl'] is not None else '—',
                reales=reales_txt, cpl_real=cpl_real_txt,
            )
    if hay_compartidos:
        meta_tr += ('<tr><td colspan="7" class="wrap note">* Varias campañas activas comparten este canal en el '
                    'Excel de Lu: el número es el total del canal, no de la campaña.</td></tr>')
    if not meta_rows:
        meta_tr = '<tr><td colspan="7">—</td></tr>'

    google_tr = ''
    google_vis = google_visibles(google_rows, mes_cerrado)
    for r in sorted(google_vis, key=lambda r: -r['gasto']):
        google_tr += (
            '<tr><td>{campana}</td><td class="num">{gasto}</td><td class="num">{conv}</td><td class="num">{cpa}</td></tr>'
        ).format(
            campana=esc(r['campana']), gasto=money(r['gasto']),
            conv=f"{r['conversiones']:.2f}".replace('.', ','),
            cpa=money(r['cpa']) if r['cpa'] is not None else '—',
        )
    google_tr += nota_ocultas(google_rows, google_vis, 4)
    if not google_vis:
        google_tr = '<tr><td colspan="4">—</td></tr>'

    gap_tr = ''
    max_gap_abs = max([abs(c['monto']) for c in gap_rows] + [1])
    gap_chart = ''
    for c in gap_rows:
        gap_tr += (
            '<tr><td class="wrap">{comp}</td><td class="num">{monto}</td><td class="num">{pctg}</td>'
            '<td class="wrap">{expl}</td></tr>'
        ).format(comp=esc(c['componente']), monto=money(c['monto']), pctg=pct(c['pct_gap']),
                  expl=esc(c['explicacion']))
        color = 'var(--color-bad)' if c['monto'] >= 0 else 'var(--color-ok)'
        gap_chart += (
            '<div class="hbar-row"><span class="hbar-label">{label}</span>'
            '<div class="bar-track"><div class="bar-fill" style="width:{w:.1f}%;background:{color}"></div></div>'
            '<span class="hbar-value">{val}</span></div>'
        ).format(label=esc(c['componente']), w=(abs(c['monto']) / max_gap_abs * 100), color=color, val=money(c['monto']))
    if not gap_rows:
        gap_tr = '<tr><td colspan="4">—</td></tr>'

    dealer_tr = ''
    max_cpl = max([d['cpl'] for d in dealer_rows if d['cpl']] + [1])
    avg_cpl = summary['cpl_promedio'] or 0
    dealer_chart = ''
    for d in dealer_rows:
        dealer_tr += (
            '<tr><td>{marca}</td><td class="num">{inv}</td><td class="num">{pcttot}</td>'
            '<td class="num">{cpl}</td><td class="num">{ratio}</td><td class="num">{ventas}</td><td>{estado}</td></tr>'
        ).format(
            marca=esc(d['marca']), inv=money(d['inversion']), pcttot=pct(d['pct_total']),
            cpl=money(d['cpl']) if d['cpl'] is not None else '—',
            ratio=(f"{d['vs_promedio']:.2f}x".replace('.', ',')) if d['vs_promedio'] is not None else '—',
            ventas=num(d['ventas']) if d['ventas'] is not None else '—', estado=badge(d['estado']),
        )
        cls_color = {'OK': 'var(--color-ok)', 'A vigilar': 'var(--color-warn)',
                     'Revisar': 'var(--color-warn)', 'Revisar prioritario': 'var(--color-bad)'}.get(d['estado'], 'var(--color-fg-muted)')
        cpl_val = d['cpl'] or 0
        dealer_chart += (
            '<div class="hbar-row"><span class="hbar-label">{label}</span>'
            '<div class="bar-track"><div class="bar-fill" style="width:{w:.1f}%;background:{color}"></div></div>'
            '<span class="hbar-value">{val}</span></div>'
        ).format(label=esc(d['marca']), w=(cpl_val / max_cpl * 100), color=cls_color, val=money(d['cpl']) if d['cpl'] else '—')
    if not dealer_rows:
        dealer_tr = '<tr><td colspan="7">—</td></tr>'

    channel_tr = ''
    for c in channel_rows:
        channel_tr += (
            '<tr><td>{canal}</td><td class="num">{leads}</td><td class="num">{inv}</td>'
            '<td class="num">{cpl}</td><td class="num">{ventas}</td><td class="num">{tasa}</td></tr>'
        ).format(
            canal=esc(c['canal']), leads=num(c['leads']) if c['leads'] is not None else '—',
            inv=money(c['inversion']) if c['inversion'] is not None else '—',
            cpl=money(c['cpl']) if c['cpl'] is not None else '—',
            ventas=num(c['ventas']) if c['ventas'] is not None else '—',
            tasa=pct(c['tasa_conv'], 2) if c['tasa_conv'] is not None else '—',
        )
    if channel_total:
        channel_tr += (
            '<tr style="font-weight:600"><td>{canal}</td><td class="num">{leads}</td><td class="num">{inv}</td>'
            '<td class="num">{cpl}</td><td class="num">{ventas}</td><td class="num">{tasa}</td></tr>'
        ).format(
            canal=esc(channel_total['canal']),
            leads=num(channel_total['leads']) if channel_total['leads'] is not None else '—',
            inv=money(channel_total['inversion']) if channel_total['inversion'] is not None else '—',
            cpl=money(channel_total['cpl']) if channel_total['cpl'] is not None else '—',
            ventas=num(channel_total['ventas']) if channel_total['ventas'] is not None else '—',
            tasa=pct(channel_total['tasa_conv'], 2) if channel_total['tasa_conv'] is not None else '—',
        )
    if channel_total and channel_total.get('ventas_canal') is not None and channel_total.get('ventas') is not None \
            and round(channel_total['ventas_canal']) != round(channel_total['ventas']):
        channel_tr += ('<tr><td colspan="6" class="wrap note">El total de ventas ({t}) es el del Excel de seguimiento, '
                       'igual que en la pestaña Comercial. El desglose por canal (pestaña Resumen) suma {c}: la diferencia '
                       'está en revisión con quien carga el Excel.</td></tr>').format(
            t=num(channel_total['ventas']), c=num(channel_total['ventas_canal']))
    if not channel_tr:
        channel_tr = '<tr><td colspan="6">—</td></tr>'

    alert_tr = ''
    if alert_rows:
        for a in alert_rows:
            alert_tr += '<tr><td>{plat}</td><td>{camp}</td><td class="num">{gasto}</td></tr>'.format(
                plat=esc(a['plataforma']), camp=esc(a['campana']), gasto=money(a['gasto']))
    else:
        alert_tr = '<tr><td colspan="3" class="alert-empty">Ninguna campaña activa gastó sin generar resultados. 👍</td></tr>'

    leads = summary['leads_totales'] or 0
    objetivo = summary['objetivo_mes'] or 0
    avance_pct = summary['avance_pct']
    proyeccion = summary['proyeccion_fin_mes']
    proyeccion_pct = summary['proyeccion_pct']
    bar_fill_pct = min(100, avance_pct) if avance_pct is not None else 0
    bar_proj_pct = min(100, proyeccion_pct) if proyeccion_pct is not None else 0

    if mes_cerrado:
        periodo_html = 'Mes: <b>{} (cerrado)</b>. El Excel de seguimiento todavía está en ese mes: este tablero pasa solo al mes nuevo cuando se actualice.'.format(MESES[now.month - 1].lower())
    else:
        periodo_html = 'Mes en curso: <b>01/{m:02d} al {d:02d}/{m:02d}/{y}</b> (día {d} de {t}).'.format(m=now.month, d=now.day, y=now.year, t=summary['dias_totales'])
    periodo_label = f"01/{now.month:02d} al {now.day:02d}/{now.month:02d}/{now.year}"
    gap_pct_label = f"{summary['gap_pct']:.1f}".replace('.', ',') + '% del gasto real'
    headline = 'El gasto real de plataforma es {} mayor que lo que el Excel de Lu tiene cargado.'.format(money(summary['gap_total'])) if summary['gap_total'] >= 0 else 'El Excel de Lu tiene cargado {} más que el gasto real de plataforma.'.format(money(abs(summary['gap_total'])))
    cruce_resumen = (
        'Gasto real de plataforma: {real} · Excel de Lu: {excel} · Diferencia: {gap} ({pctg})'
    ).format(real=money(summary['gasto_real_total']), excel=money(summary['inversion_excel']),
              gap=money(summary['gap_total']), pctg=gap_pct_label)

    google_warning_html = ''
    if google_unavailable:
        google_warning_html = (
            '<p class="note warn-note">⚠️ Google Ads no disponible en este snapshot ({reason}). '
            'Excluido de los totales de gasto y del cruce con el Excel de hoy — no es gasto real $0, '
            'es que no se pudo consultar. Se vuelve a intentar mañana automáticamente.</p>'
        ).format(reason=esc(google_raw.get('reason', 'error de conexión')))
    elif google_stale:
        google_warning_html = (
            '<p class="note warn-note">⚠️ Google Ads: mostrando el último dato disponible del '
            '{as_of}. En cuanto se pueda volver a consultar, se actualiza solo.</p>'
        ).format(as_of=esc(google_raw.get('as_of', '?')))

    updated_at = hoy_real.strftime('%d/%m/%Y %H:%M')

    html = TEMPLATE.format(
        archivo_banner_html='<!--ARCHIVO-->', selector_mes_html=selector_mes_html(),
        comparativo_html=comparativo_html, evolucion_html=evolucion_html,
        updated_at=updated_at,
        periodo_html=periodo_html,
        periodo_label=periodo_label,
        dia=now.day,
        dias_totales=summary['dias_totales'],
        headline=esc(headline),
        gasto_meta=money(summary['gasto_meta']),
        gasto_google=money(summary['gasto_google']),
        gasto_total=money(summary['gasto_real_total']),
        gap_total=money(summary['gap_total']),
        gap_pct_sub=gap_pct_label,
        google_warning_html=google_warning_html,
        avance_leads=num(leads), avance_objetivo=num(objetivo),
        avance_pct=pct(avance_pct) if avance_pct is not None else '—',
        avance_proyeccion=num(proyeccion) if proyeccion is not None else '—',
        avance_proyeccion_pct=pct(proyeccion_pct) if proyeccion_pct is not None else '—',
        bar_fill_pct=bar_fill_pct, bar_proj_pct=bar_proj_pct,
        alert_rows=alert_tr,
        meta_rows=meta_tr,
        google_rows=google_tr,
        cruce_resumen=esc(cruce_resumen),
        gap_chart=gap_chart,
        gap_rows=gap_tr,
        dealer_chart=dealer_chart,
        avg_cpl_label=money(avg_cpl),
        dealer_rows=dealer_tr,
        channel_rows=channel_tr,
        signals_html=signals_html,
        entrega_html=entrega_html, cpv_rows=cpv_rows, cpv_mes=cpv_mes, escala_google=escala_google, escala_meta=escala_meta, creatividades_rows=creatividades_rows, trafico_rows=trafico_rows, historico_html=historico_html,
    )

    # Foto del mes (03/12): solo en modo normal, así la foto final del mes es la del último día
    # del mes y no mezcla el Google Ads del mes nuevo (la planilla de Tomás solo trae el mes en curso).
    html_archivo = None
    if not mes_cerrado:
        banner = ('<p class="archivo-banner">Foto del cierre de {mes} {y}: así quedó el tablero el {d}. '
                  'Estos números ya no se actualizan.</p>').format(
            mes=MESES[now.month - 1].lower(), y=now.year, d=hoy_real.strftime('%d/%m/%Y'))
        html_archivo = html.replace('<!--ARCHIVO-->', banner)
    escribir_archivo(html_archivo, now, now.strftime('%Y-%m'))
    html = html.replace('<!--ARCHIVO-->', '')

    out_path = os.path.join(HERE, 'output.html')
    with open(out_path, 'w', encoding='utf-8') as f:
        f.write(html)
    print('Wrote', out_path, len(html), 'bytes')


TEMPLATE = r"""<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Pulso de Pauta BRUM</title>
<style>
  :root {{
    --color-fg: #1a1a18; --color-fg-muted: #6b6b63; --color-bg: #ffffff; --color-panel: #f7f7f3;
    --color-border-line: #e6e4dd; --color-ok: #2f7a3c; --color-warn: #b5750f; --color-bad: #b93c3c;
    --font-sans: -apple-system, BlinkMacSystemFont, "Segoe UI", Helvetica, Arial, sans-serif;
    --font-serif: Georgia, "Times New Roman", serif;
  }}
  @media (prefers-color-scheme: dark) {{
    :root:not([data-theme="light"]) {{
      --color-fg: #ece9e2; --color-fg-muted: #9c9a92; --color-bg: #15140f; --color-panel: #1d1c16;
      --color-border-line: #332f23; --color-ok: #6fc37c; --color-warn: #e2a640; --color-bad: #e2726a;
    }}
  }}
  :root[data-theme="dark"] {{
    --color-fg: #ece9e2; --color-fg-muted: #9c9a92; --color-bg: #15140f; --color-panel: #1d1c16;
    --color-border-line: #332f23; --color-ok: #6fc37c; --color-warn: #e2a640; --color-bad: #e2726a;
  }}
  * {{ box-sizing: border-box; }}
  body {{ margin: 0; background: var(--color-bg); color: var(--color-fg); font-family: var(--font-sans); }}
  .wrap {{ max-width: 980px; margin: 0 auto; padding: 32px 16px 64px; }}
  h1, h2 {{ font-family: var(--font-serif); font-weight: 400; }}
  .eyebrow {{ font-size: 0.75em; letter-spacing: 1.5px; text-transform: uppercase; color: var(--color-fg-muted); margin: 0 0 6px; }}
  h1 {{ font-size: 1.9em; margin: 0 0 10px; }}
  .lead {{ font-size: 1.15em; margin: 0 0 8px; }}
  .note {{ color: var(--color-fg-muted); font-size: 0.85em; margin: 4px 0; max-width: 60em; }}
  .note.warn-note {{ color: var(--color-warn); }}
  header {{ margin-bottom: 32px; }}
  section {{ margin-bottom: 36px; }}
  h2 {{ font-size: 1.3em; margin: 0 0 8px; }}
  .section-note {{ color: var(--color-fg-muted); font-size: 0.9em; margin: 0 0 14px; max-width: 60em; }}

  .kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(13em, 1fr)); gap: 14px; }}
  .kpi-card {{ background: var(--color-panel); border: 1px solid var(--color-border-line); border-radius: 10px; padding: 16px; display: flex; flex-direction: column; gap: 4px; }}
  .kpi-card .kpi-label {{ font-size: 0.8em; color: var(--color-fg-muted); }}
  .kpi-card .kpi-value {{ font-family: var(--font-serif); font-size: 1.9em; font-variant-numeric: tabular-nums; line-height: 1.1; }}
  .kpi-card .kpi-sub {{ font-size: 0.8em; color: var(--color-fg-muted); }}
  .kpi-card.bad .kpi-value {{ color: var(--color-bad); }}

  .dash-table-wrap {{ overflow-x: auto; }}
  table.pulso-table {{ width: 100%; border-collapse: collapse; font-size: 0.9em; font-variant-numeric: tabular-nums; }}
  table.pulso-table th, table.pulso-table td {{ text-align: left; padding: 8px 10px; border-bottom: 1px solid var(--color-border-line); white-space: nowrap; }}
  table.pulso-table th {{ color: var(--color-fg-muted); font-weight: 600; font-size: 0.75em; text-transform: uppercase; letter-spacing: 0.5px; }}
  table.pulso-table td.num, table.pulso-table th.num {{ text-align: right; }}
  table.pulso-table td.wrap, table.pulso-table th.wrap {{ white-space: normal; max-width: 28em; }}

  .badge {{ display: inline-block; padding: 0.15em 0.6em; border-radius: 999px; font-size: 0.78em; font-weight: 600; }}
  .badge.ok {{ background: color-mix(in srgb, var(--color-ok) 18%, transparent); color: var(--color-ok); }}
  .badge.warn {{ background: color-mix(in srgb, var(--color-warn) 18%, transparent); color: var(--color-warn); }}
  .badge.bad {{ background: color-mix(in srgb, var(--color-bad) 18%, transparent); color: var(--color-bad); }}

  .hbar-row {{ display: grid; grid-template-columns: 16em 1fr 7em; gap: 10px; align-items: center; margin-bottom: 8px; font-size: 0.85em; }}
  .hbar-label {{ color: var(--color-fg-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
  .hbar-value {{ text-align: right; font-variant-numeric: tabular-nums; }}
  .bar-track {{ position: relative; height: 10px; border-radius: 999px; background: var(--color-border-line); overflow: visible; }}
  .bar-fill {{ position: absolute; left: 0; top: 0; height: 100%; border-radius: 999px; }}
  .chart-box {{ background: var(--color-panel); border: 1px solid var(--color-border-line); border-radius: 10px; padding: 16px; margin-bottom: 14px; }}
  .chart-box .avg-label {{ font-size: 0.75em; color: var(--color-fg-muted); margin-top: 6px; }}

  details.methodology {{ background: var(--color-panel); border: 1px solid var(--color-border-line); border-radius: 10px; padding: 16px; }}
  details.methodology summary {{ cursor: pointer; font-weight: 600; }}
  details.methodology ul {{ margin: 10px 0 0; padding-left: 1.2em; }}
  details.methodology li {{ margin-bottom: 6px; color: var(--color-fg-muted); font-size: 0.9em; }}

  .legend {{ display: flex; flex-wrap: wrap; gap: 8px 20px; margin-top: 10px; font-size: 0.8em; color: var(--color-fg-muted); align-items: baseline; }}
  .legend .legend-item {{ display: inline-flex; align-items: baseline; gap: 6px; }}

  .goal-card {{ background: var(--color-panel); border: 1px solid var(--color-border-line); border-radius: 10px; padding: 16px; display: flex; flex-direction: column; gap: 10px; }}
  .goal-row {{ display: flex; justify-content: space-between; align-items: baseline; font-size: 0.9em; gap: 14px; flex-wrap: wrap; }}
  .goal-value {{ font-variant-numeric: tabular-nums; font-weight: 600; }}
  .goal-bar-track {{ position: relative; height: 10px; border-radius: 999px; background: var(--color-border-line); overflow: visible; }}
  .goal-bar-fill {{ position: absolute; left: 0; top: 0; height: 100%; border-radius: 999px; background: var(--color-ok); }}
  .goal-bar-proj {{ position: absolute; top: -3px; width: 2px; height: 16px; background: var(--color-fg-muted); }}
  .goal-sub {{ font-size: 0.8em; color: var(--color-fg-muted); }}
  .alert-empty {{ color: var(--color-fg-muted); font-size: 0.9em; font-style: italic; }}

  .signals {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(17em, 1fr)); gap: 14px; }}
  .sig-card {{ background: var(--color-panel); border: 1px solid var(--color-border-line); border-left-width: 4px; border-radius: 10px; padding: 16px; display: flex; flex-direction: column; gap: 6px; }}
  .sig-card.ok {{ border-left-color: var(--color-ok); }}
  .sig-card.warn {{ border-left-color: var(--color-warn); }}
  .sig-card.bad {{ border-left-color: var(--color-bad); }}
  .sig-card.nodata, .sig-card.nometa {{ border-left-color: var(--color-border-line); border-left-style: dashed; }}
  .sig-head {{ display: flex; justify-content: space-between; align-items: flex-start; gap: 10px; }}
  .sig-title {{ font-size: 0.85em; font-weight: 600; }}
  .sig-value {{ font-family: var(--font-serif); font-size: 2.2em; line-height: 1.1; font-variant-numeric: tabular-nums; }}
  .sig-unit {{ font-family: var(--font-sans); font-size: 0.4em; color: var(--color-fg-muted); }}
  .sig-detail {{ font-size: 0.85em; }}
  .sig-delta {{ font-size: 0.8em; color: var(--color-fg-muted); font-variant-numeric: tabular-nums; }}
  .sig-delta.good {{ color: var(--color-ok); }}
  .sig-delta.bad {{ color: var(--color-bad); }}
  .sig-context {{ font-size: 0.78em; color: var(--color-fg-muted); border-top: 1px solid var(--color-border-line); padding-top: 6px; margin-top: 2px; }}
  table.pulso-table tr.group-row td {{ font-weight: 600; font-size: 0.8em; text-transform: uppercase; letter-spacing: 0.5px; color: var(--color-fg-muted); background: var(--color-panel); }}
  .minis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(16em, 1fr)); gap: 14px; }}
  .chart-box.mini {{ margin-bottom: 0; }}
  .mini-title {{ font-size: 0.8em; color: var(--color-fg-muted); font-weight: 600; text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 10px; }}
  .vchart {{ display: flex; gap: 6px; align-items: flex-end; height: 120px; }}
  .vcol {{ flex: 1; display: flex; flex-direction: column; align-items: center; gap: 4px; height: 100%; }}
  .vbar-track {{ flex: 1; width: 100%; display: flex; align-items: flex-end; }}
  .vbar {{ width: 100%; background: var(--color-fg-muted); border-radius: 4px 4px 0 0; min-height: 2px; }}
  .vcol:last-child .vbar {{ background: var(--color-fg); }}
  .vval {{ font-size: 0.68em; font-variant-numeric: tabular-nums; white-space: nowrap; }}
  .vlab {{ font-size: 0.72em; color: var(--color-fg-muted); }}
  #entrega {{ margin-bottom: 24px; display: flex; flex-direction: column; gap: 8px; }}
  .entrega-alerta {{ border-radius: 10px; padding: 12px 16px; font-weight: 600; font-size: 0.95em; }}
  .entrega-alerta.bad {{ background: color-mix(in srgb, var(--color-bad) 15%, transparent); color: var(--color-bad); border: 1px solid var(--color-bad); }}
  .entrega-alerta.warn {{ background: color-mix(in srgb, var(--color-warn) 15%, transparent); color: var(--color-warn); border: 1px solid var(--color-warn); }}
  .entrega-lineas {{ font-size: 0.82em; color: var(--color-fg-muted); line-height: 1.6; }}
  table.pulso-table td.strong {{ font-weight: 600; }}
  table.pulso-table .ref {{ color: var(--color-fg-muted); font-size: 0.85em; }}
  h3.sub {{ font-size: 0.85em; font-weight: 600; margin: 18px 0 8px; color: var(--color-fg-muted); text-transform: uppercase; letter-spacing: 0.5px; }}
  .badge.nodata, .badge.nometa {{ background: transparent; color: var(--color-fg-muted); border: 1px dashed var(--color-fg-muted); }}

  .cmp {{ font-size: 0.85em; color: var(--color-fg-muted); white-space: nowrap; }}
  .cmp.good {{ color: var(--color-ok); font-weight: 600; }}
  .cmp.bad {{ color: var(--color-bad); font-weight: 600; }}
  .cmp.sin {{ font-style: italic; }}
  .archivo-banner {{ background: color-mix(in srgb, var(--color-warn) 14%, transparent); border: 1px solid var(--color-warn); color: var(--color-fg); border-radius: 10px; padding: 10px 14px; font-size: 0.9em; margin: 0 0 16px; }}
  .mes-sel-wrap {{ display: flex; align-items: center; gap: 8px; margin: 12px 0 0; font-size: 0.85em; color: var(--color-fg-muted); }}
  .mes-sel-wrap[hidden] {{ display: none; }}
  .mes-sel-wrap select {{ font: inherit; color: var(--color-fg); background: var(--color-panel); border: 1px solid var(--color-border-line); border-radius: 8px; padding: 6px 10px; }}
  .vistas {{ display: flex; gap: 24px; border-bottom: 1px solid var(--color-border-line); margin: 0 0 28px; }}
  .vistas button {{ font: inherit; background: none; border: 0; border-bottom: 2px solid transparent; padding: 10px 2px; cursor: pointer; color: var(--color-fg-muted); font-size: 0.8em; letter-spacing: 1.5px; text-transform: uppercase; }}
  .vistas button[aria-selected="true"] {{ color: var(--color-fg); border-bottom-color: var(--color-fg); font-weight: 600; }}
  [data-vista][hidden] {{ display: none; }}

  footer {{ margin-top: 40px; color: var(--color-fg-muted); font-size: 0.78em; }}
  @media (max-width: 640px) {{
    .hbar-row {{ grid-template-columns: 8em 1fr 5.5em; }}
    table.pulso-table th, table.pulso-table td {{ padding: 6px 7px; }}
  }}
</style>
</head>
<body>
<div class="wrap">
  {archivo_banner_html}
  <header>
    <p class="eyebrow">BRUM — Pauta · Pulso (snapshot diario)</p>
    <h1>Pulso de Pauta</h1>
    <p class="lead">Gasto real de pauta del mes (Meta + Google): {gasto_total}.</p>
    <p class="note">
      {periodo_html}
      Esta página se regenera automáticamente una vez por día con datos de Meta Ads, Google Ads y el Excel de Lu.
      El diagnóstico narrativo, las recomendaciones y el seguimiento de pedidos siguen exclusivamente en el PDF semanal.
    </p>
    <p class="note">Datos actualizados: <b>{updated_at}</b></p>
    {google_warning_html}
    {selector_mes_html}
  </header>

  <div class="vistas" role="tablist">
    <button type="button" role="tab" data-ir="mes" aria-selected="true">El mes</button>
    <button type="button" role="tab" data-ir="evolucion" aria-selected="false">Evolución</button>
  </div>

  <div data-vista="mes">
  {entrega_html}

  <section id="senales">
    <h2>Cómo viene la cuenta</h2>
    <div class="signals">{signals_html}</div>
  </section>

  {comparativo_html}

  <section class="kpis" id="resumen">
    <div class="kpi-card">
      <span class="kpi-label">Gasto Meta Ads</span>
      <span class="kpi-value">{gasto_meta}</span>
      <span class="kpi-sub">Campañas activas, mes en curso</span>
    </div>
    <div class="kpi-card">
      <span class="kpi-label">Gasto Google Ads</span>
      <span class="kpi-value">{gasto_google}</span>
      <span class="kpi-sub">Campañas Search, mes en curso</span>
    </div>
    <div class="kpi-card">
      <span class="kpi-label">Gasto real total</span>
      <span class="kpi-value">{gasto_total}</span>
      <span class="kpi-sub">Meta + Google, plataforma</span>
    </div>
  </section>

  <section id="objetivo">
    <h2>Avance hacia el objetivo del mes</h2>
    <div class="goal-card">
      <div class="goal-row">
        <span>Leads reales: <span class="goal-value">{avance_leads}</span> de <span class="goal-value">{avance_objetivo}</span> ({avance_pct})</span>
        <span class="goal-sub">Proyección a fin de mes: <span class="goal-value">{avance_proyeccion}</span> ({avance_proyeccion_pct} del objetivo)</span>
      </div>
      <div class="goal-bar-track">
        <div class="goal-bar-fill" style="width:{bar_fill_pct:.1f}%"></div>
        <div class="goal-bar-proj" style="left:{bar_proj_pct:.1f}%"></div>
      </div>
    </div>
  </section>

  <section id="alertas">
    <h2>Campañas con gasto y cero resultados</h2>
    <p class="section-note">Campañas activas que gastaron en el periodo pero no sumaron ningún resultado ni conversión. Es un hecho, no un diagnóstico de causa.</p>
    <div class="dash-table-wrap">
      <table class="pulso-table">
        <thead><tr><th>Plataforma</th><th>Campaña</th><th class="num">Gasto</th></tr></thead>
        <tbody>{alert_rows}</tbody>
      </table>
    </div>
  </section>

  <section id="meta">
    <h2>Meta Ads por campaña</h2>
    <p class="section-note">Gasto y costo por resultado de cada campaña activa, mes en curso, agrupadas según el objetivo de la campaña en Meta: primero las de leads, después el resto. "Leads reales" son los que registra el sheet de Lu para el canal de esa campaña, y "Costo por lead real" divide el gasto de la campaña por esos leads. Las columnas en gris son solo referencia: lo que reporta Meta (puede incluir clics o conversaciones, y no siempre coincide con un lead real). No incluye las Campañas 1, 2 y 3 (BYD terminal).</p>
    <div class="dash-table-wrap">
      <table class="pulso-table">
        <thead><tr><th>Campaña</th><th class="num">Gasto</th><th class="num">Leads reales (sheet de Lu)</th><th class="num">Costo por lead real</th><th class="ref">Referencia: qué reporta Meta</th><th class="num ref">Cantidad</th><th class="num ref">Costo / resultado</th></tr></thead>
        <tbody>{meta_rows}</tbody>
      </table>
    </div>
  </section>

  <section id="google">
    <h2>Google Ads por campaña</h2>
    <p class="section-note">Campañas activas con gasto en el mes. Las pausadas o sin gasto no se listan, pero lo que hayan gastado sí suma en los totales.</p>
    <div class="dash-table-wrap">
      <table class="pulso-table">
        <thead><tr><th>Campaña</th><th class="num">Gasto</th><th class="num">Conversiones</th><th class="num">CPA</th></tr></thead>
        <tbody>{google_rows}</tbody>
      </table>
    </div>
  </section>

  <section id="canales">
    <h2>Leads por canal: CPL promedio y conversión a venta</h2>
    <p class="section-note">Leads reales, inversión y costo por lead de cada canal según el Excel de Lu (fila TOTAL de "INV x CONCE Proyección"); ventas por canal según la pestaña Resumen del mismo Excel, donde se consolida el origen de cada venta. Mes en curso. Los canales orgánicos no tienen gasto de pauta asociado, por eso no muestran CPL. No incluye las Campañas 1, 2 y 3 (BYD terminal), que son un negocio aparte y no están en este Excel.</p>
    <div class="dash-table-wrap">
      <table class="pulso-table">
        <thead><tr><th>Canal</th><th class="num">Leads</th><th class="num">Inversión</th><th class="num">CPL</th><th class="num">Ventas</th><th class="num">Tasa de conv. a venta</th></tr></thead>
        <tbody>{channel_rows}</tbody>
      </table>
    </div>
  </section>

  <section id="escalar">
    <h2>¿Dónde rinde más un peso extra?</h2>
    <p class="section-note">Señales con reglas fijas, mes en curso. No son recomendaciones: muestran dónde hay demanda sin cubrir a un costo eficiente. El detalle de las reglas está en "Cómo se construye este pulso".</p>
    <h3 class="sub">Google Ads · campañas limitadas por presupuesto</h3>
    <div class="dash-table-wrap">
      <table class="pulso-table">
        <thead><tr><th>Campaña</th><th class="num">Gasto</th><th class="num">$/conversión</th><th class="num">Impr. perdidas por presupuesto</th><th>Señal</th></tr></thead>
        <tbody>{escala_google}</tbody>
      </table>
    </div>
    <h3 class="sub">Meta · Formulario Por Marca, por conjunto de anuncios</h3>
    <div class="dash-table-wrap">
      <table class="pulso-table">
        <thead><tr><th>Marca</th><th class="num">Gasto</th><th class="num">Leads reales (sheet)</th><th class="num">Costo por lead real</th><th class="num">Frecuencia</th><th>Señal</th></tr></thead>
        <tbody>{escala_meta}</tbody>
      </table>
    </div>
  </section>

  <section id="trafico-web">
    <h2>Tráfico pago a la web</h2>
    <p class="section-note">Clics al enlace y visitas a la landing (la página terminó de cargar) que generaron los anuncios en el mes. Meta: por campaña, ordenado por visitas a la landing; el costo es gasto ÷ visitas a la landing, y solo se muestra en las campañas cuyo objetivo es llevar gente a la web (en las de formulario o mensajes, el objetivo pasa dentro de Meta y las visitas son un efecto secundario). Google: clics de cada campaña de Search y costo por clic. El tráfico orgánico de redes a la web se suma cuando esté conectado Google Analytics.</p>
    <div class="dash-table-wrap">
      <table class="pulso-table">
        <thead><tr><th>Plataforma</th><th>Campaña</th><th class="num">Clics</th><th class="num">Visitas a la landing</th><th class="num">Costo</th></tr></thead>
        <tbody>{trafico_rows}</tbody>
      </table>
    </div>
  </section>

  <section id="costo-venta">
    <h2>Costo por venta por canal · {cpv_mes}</h2>
    <p class="section-note">Último mes con ventas cerradas, según la pestaña Resumen del Excel de Lu. El costo por lead no alcanza para decidir: un canal con leads caros puede convertir más a venta. La columna "% inversión / % ventas" muestra qué parte de la inversión de pauta se llevó cada canal y qué parte de las ventas de pauta generó.</p>
    <div class="dash-table-wrap">
      <table class="pulso-table">
        <thead><tr><th>Canal</th><th class="num">Inversión</th><th class="num">Ventas</th><th class="num">Costo por venta</th><th class="num">% inversión / % ventas</th><th>Lectura</th></tr></thead>
        <tbody>{cpv_rows}</tbody>
      </table>
    </div>
  </section>


  <section id="dealers">
    <h2>CPL por concesionario vs. promedio de cuenta</h2>
    <p class="section-note">Top 10 marcas por inversión en el Excel, mes en curso. El promedio de cuenta surge de dividir la inversión total pauta por los leads reales totales del mes (incluye leads orgánicos, que diluyen el promedio).</p>
    <div class="chart-box">
      {dealer_chart}
      <div class="avg-label">Línea de promedio de cuenta: {avg_cpl_label}</div>
    </div>
    <div class="dash-table-wrap">
      <table class="pulso-table">
        <thead><tr><th>Marca</th><th class="num">Inversión</th><th class="num">% del total</th><th class="num">CPL</th><th class="num">vs. promedio</th><th class="num">Ventas</th><th>Estado</th></tr></thead>
        <tbody>{dealer_rows}</tbody>
      </table>
    </div>
    <div class="legend">
      <span class="legend-item"><span class="badge ok">OK</span> CPL igual o por debajo del promedio de cuenta (1x o menos)</span>
      <span class="legend-item"><span class="badge warn">A vigilar</span> Entre 1x y 1,3x el promedio</span>
      <span class="legend-item"><span class="badge warn">Revisar</span> Entre 1,3x y 2x el promedio</span>
      <span class="legend-item"><span class="badge bad">Revisar prioritario</span> Más de 2x el promedio</span>
    </div>
  </section>

  </div>

  <div data-vista="evolucion" hidden>
  <section id="evolucion">
    <h2>Evolución mes a mes</h2>
    <p class="section-note">Total de pauta de cada mes cerrado, según la pestaña Resumen del Excel de Lu (fila "Total Paid"). La flecha compara contra el mes anterior: verde = mejor, rojo = peor; la inversión va sin color. Montos en pesos de cada mes, sin ajustar por inflación. Costo por lead, costo por venta y conversión se recalculan como inversión ÷ leads, inversión ÷ ventas y ventas ÷ leads.</p>
    {evolucion_html}
  </section>

  <section id="historico">
    <h2>Últimos 6 meses en gráficos</h2>
    {historico_html}
  </section>
  </div>

  <script>
  (function () {{
    var botones = document.querySelectorAll('.vistas button');
    function ir(v) {{
      botones.forEach(function (b) {{ b.setAttribute('aria-selected', b.dataset.ir === v ? 'true' : 'false'); }});
      document.querySelectorAll('[data-vista]').forEach(function (d) {{ d.hidden = d.dataset.vista !== v; }});
    }}
    botones.forEach(function (b) {{ b.addEventListener('click', function () {{
      ir(b.dataset.ir);
      try {{ history.replaceState(null, '', b.dataset.ir === 'mes' ? location.pathname : '#evolucion'); }} catch (e) {{}}
    }}); }});
    if (location.hash === '#evolucion') ir('evolucion');
  }})();
  </script>

  <details class="methodology">
    <summary>Cómo se construye este pulso</summary>
    <ul>
      <li>Señales de cuenta: (1) proyección de leads a fin de mes ÷ objetivo, del Excel de Lu — verde desde 100%, amarillo entre 80% y 100%, rojo debajo de 80%; el contexto cuenta los concesionarios con objetivo que proyectan menos del 60% de su meta. (2) Costo por lead de la pauta del mes (fila "Total Paid" de la pestaña Resumen de Lu) contra el mes anterior — verde si es igual o más barato, amarillo hasta 15% más caro, rojo si sube más. (3) Gasto real Meta + Google proyectado a fin de mes contra el presupuesto del mes — verde entre 90% y 105%, amarillo entre 80% y 115%, rojo fuera de eso; sin presupuesto cargado muestra "Sin dato". (4) Presupuesto extra estimado: leads que faltan entre la proyección a fin de mes y el objetivo × costo por lead actual de la pauta; se recalcula cada día sobre la proyección, sin esperar al cierre. Es un piso: supone que los leads extra cuestan lo mismo que los actuales. (5) Ritmo diario: leads reales ÷ días transcurridos, contra los leads por día que harían falta en los días restantes (días según el Excel de Lu); toma el mismo color que la señal 1. La comparación "hace una semana" usa el valor guardado 7 días antes dentro del mismo mes.</li>
      <li>¿Dónde rinde más un peso extra? Google: "Margen para escalar" = pierde 10% o más de impresiones por presupuesto y su costo por conversión es igual o menor al promedio de la cuenta; "Limitada, pero cara" = pierde 10% o más por presupuesto pero cuesta más que el promedio; "Estable" = pierde menos de 10%. Dato de impresiones perdidas: planilla puente de Looker Studio. Meta (conjuntos activos de Formulario Por Marca; los leads son los del sheet de Lu en Meta Formulario, sumando los concesionarios de cada marca según la pestaña "Inversion Oportunidades"; si una marca no se puede relacionar, se usan los leads de Meta y se marca "(Meta)"): "Saturándose" = frecuencia del mes de 3 o más; "Costo alto" = costo por lead mayor a 1,3x el promedio de la campaña; "Vigilar frecuencia" = frecuencia entre 2,5 y 3; "Margen para escalar" = costo por lead igual o menor al promedio y frecuencia menor a 2,5; "Estable" = el resto.</li>
      <li>Alertas de entrega: se compara el gasto de cada uno de los dos últimos días contra el presupuesto diario de la plataforma (presupuesto del mes ÷ días del mes). Si los dos días están en 5% o menos: "sin entrega"; si están en 50% o menos: "consumo bajo". Meta usa el gasto diario por campaña (sin las campañas de BYD terminal); Google usa la diferencia entre los acumulados de reportes de Looker Studio de días consecutivos.</li>
      <li>Costo por venta por canal e histórico: salen de la pestaña Resumen del Excel de Lu (último mes cerrado y los 6 meses cerrados anteriores). El costo por venta se recalcula siempre como inversión ÷ ventas, sin usar la columna del Excel, para que todos los meses se calculen igual.</li>
      <li>Contra el mismo período del mes anterior: del día 1 a hoy contra del día 1 al mismo día del mes anterior (si el mes anterior es más corto, hasta su último día). Meta se consulta a la API para los dos períodos, sin las campañas de BYD terminal. Google Ads y los leads del Excel de Lu se comparan contra el valor que el tablero guardó ese día del mes anterior; si ese día no se guardó nada, la fila dice "sin dato". Mientras el Excel de Lu siga en el mes anterior (cierre), esta comparación no se muestra.</li>
      <li>Selector de mes: el último día de cada mes se guarda una foto fija del tablero, que ya no cambia. La foto se toma de la última actualización del mes, no de los días de cierre siguientes, para no mezclar el Google Ads del mes nuevo. La foto de noviembre 2026 es la del 30/11 (todavía con el formato anterior, sin pestañas).</li>
      <li>Meta Ads y Google Ads: gasto y resultados reales desde el día 1 del mes en curso hasta hoy. Esta página se regenera una vez por día (no en vivo, a diferencia de la versión que vive en Claude).</li>
      <li>Excel de Lu: fila TOTAL y detalle por concesionario de la hoja "INV x CONCE Proyección". Si Lu arma una pestaña nueva para el próximo mes con otro nombre, hay que avisarle a Claude para actualizar el rango.</li>
      <li>Campaña 1 (Prioritarios), Campaña 2 (Genérica BYD + no prioritarios) y Campaña 3 (Escala Seal 5, sumada el 25/11) son un trabajo aparte que se le hace directamente a la terminal BYD, no a los concesionarios Brum. Se excluyen por completo de este tablero — de la tabla de Meta Ads, de la inversión total y de cualquier cruce — porque nunca van a aparecer en el Excel de Lu (corregido 20/11 por aclaración directa de Agos).</li>
      <li>El CPL por concesionario usa inversión reportada en el Excel ÷ leads reales reportados en el Excel, igual que en el informe semanal. El semáforo es puramente por CPL vs. promedio: más de 2x es "Revisar prioritario", entre 1,3x y 2x es "Revisar", entre 1x y 1,3x es "A vigilar", 1x o menos es "OK".</li>
      <li>Leads por canal: toma directamente las columnas que el Excel de Lu ya calcula por canal (Google Pauta, Meta Oportunidades, Meta Formulario, Filtrado de Leads/WhatsApp, y los dos orgánicos). El CPL de cada canal es inversión ÷ leads reales de ese canal; la tasa de conversión a venta es ventas ÷ leads reales de ese canal, tal cual las carga Lu. La fila TOTAL incluye los leads orgánicos, que diluyen el CPL y la tasa de conversión promedio de cuenta.</li>
      <li>El avance hacia el objetivo del mes y la proyección a fin de mes usan las columnas que el propio Excel de Lu ya calcula (objetivo, reales y proyectados a fin de mes).</li>
      <li>La alerta de campañas con gasto y cero resultados es un hecho objetivo (gasto &gt; 0 y resultado = 0), sin interpretar la causa.</li>
      <li>Esta vista es solo números: diagnóstico, recomendaciones y seguimiento de pedidos siguen en el PDF semanal, no acá.</li>
    </ul>
  </details>

  <footer>Pulso de Pauta BRUM · snapshot generado automáticamente por MOW Digital · no requiere inicio de sesión</footer>
</div>
</body>
</html>
"""

if __name__ == '__main__':
    main()
