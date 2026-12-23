#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador estatico del "Pulso de Pauta BRUM" para Netlify.
"""
import json
import os
import re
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


# ---------------------------------------------------------------------------
# PLAN VS. REAL POR CONCESIONARIO (agregado 23/12, pedido de Agos).
# Compara el plan del mes (scripts/plan_presupuesto.json, sale de la planilla
# "Presupuesto enero por concesionario": cuota x CPL de la marca) contra lo que
# va del mes en el Excel de Lu (INV x CONCE: inversión, leads reales y
# proyectados a fin de mes). Si no hay plan para el mes, muestra "Sin plan".
# ---------------------------------------------------------------------------
PLAN_RITMO_ALTO = 1.15      # gasta 15% más rápido que lo planeado
PLAN_RITMO_BAJO = 0.85      # gasta 15% más lento que lo planeado
PLAN_CPL_ALTO = 1.15        # CPL real 15% arriba del planeado
PLAN_CUOTA_MIN = 0.90       # proyección de leads por debajo del 90% de la cuota


def _plan_json():
    here = os.path.dirname(os.path.abspath(__file__))
    rutas = [os.path.join(here, 'plan_presupuesto.json'), os.path.join(here, 'scripts', 'plan_presupuesto.json'),
             '/root/brum-pages-repo/scripts/plan_presupuesto.json']
    for r in rutas:
        if os.path.exists(r):
            try:
                return json.load(open(r, encoding='utf-8'))
            except (ValueError, OSError):
                return {}
    return {}


def calc_plan_vs_real(excel_rows, excel_values, now):
    plan = (_plan_json() or {}).get(now.strftime('%Y-%m'))
    if not plan or not plan.get('concesionarios'):
        return None
    try:
        dias_trans = parse_num(excel_values[1][7]) or now.day
        dias_tot = parse_num(excel_values[1][9]) or 30
    except (IndexError, TypeError):
        dias_trans, dias_tot = now.day, 30
    avance = min(max(dias_trans / dias_tot, 0.01), 1.0) if dias_tot else 1.0
    reales = {(r['marca'] or '').strip().lower(): r for r in excel_rows if r['marca'] != 'TOTAL'}
    filas = []
    for c in plan['concesionarios']:
        r = reales.get((c.get('concesionario') or '').strip().lower(), {})
        pres = c.get('presupuesto') or 0
        inv = r.get('inv_total') or 0
        leads = r.get('leads_reales') or 0
        proy = r.get('proyectado_fin_mes')
        cuota = c.get('cuota') or 0
        cpl_plan = c.get('cpl_plan')
        cpl_real = (inv / leads) if leads else None
        ritmo = (inv / (pres * avance)) if pres else None
        cpl_ratio = (cpl_real / cpl_plan) if (cpl_real and cpl_plan) else None
        proy_ratio = (proy / cuota) if (proy is not None and cuota) else None
        if not r:
            estado, cls = 'Sin datos en el Excel', 'nometa'
        elif cpl_ratio and cpl_ratio > PLAN_CPL_ALTO and proy_ratio is not None and proy_ratio < PLAN_CUOTA_MIN:
            estado, cls = 'No llega · leads caros', 'bad'
        elif proy_ratio is not None and proy_ratio < PLAN_CUOTA_MIN and ritmo is not None and ritmo < PLAN_RITMO_BAJO:
            estado, cls = 'No llega · falta inversión', 'bad'
        elif proy_ratio is not None and proy_ratio < PLAN_CUOTA_MIN:
            estado, cls = 'No llega a la cuota', 'bad'
        elif ritmo is not None and ritmo > PLAN_RITMO_ALTO:
            estado, cls = 'Gasta de más', 'warn'
        elif cpl_ratio and cpl_ratio > PLAN_CPL_ALTO:
            estado, cls = 'Leads caros', 'warn'
        elif ritmo is not None and ritmo < PLAN_RITMO_BAJO:
            estado, cls = 'Gasta de menos', 'warn'
        else:
            estado, cls = 'En línea', 'ok'
        filas.append(dict(concesionario=c.get('concesionario'), marca=c.get('marca'), esquema=c.get('esquema') or 'Fee',
                          pres=pres, pres_a_hoy=pres * avance, inv=inv, ritmo=ritmo, cuota=cuota, leads=leads, proy=proy,
                          cpl_plan=cpl_plan, cpl_real=cpl_real, estado=estado, cls=cls))
    orden = {'bad': 0, 'warn': 1, 'nometa': 2, 'ok': 3}
    filas.sort(key=lambda f: (orden.get(f['cls'], 9), -(f['pres'] or 0)))
    return dict(filas=filas, avance=avance, dias_trans=dias_trans, dias_tot=dias_tot,
                nota=plan.get('nota') or '', total_pres=sum(f['pres'] for f in filas),
                total_inv=sum(f['inv'] for f in filas))


def render_plan_vs_real(d):
    cab = ('<section id="plan">\n    <h2>Plan vs. real por concesionario</h2>\n'
           '    <p class="section-note"><b>Qué mirar:</b> la columna Estado. Rojo = no llega a su cuota de leads; '
           'amarillo = gasta más rápido o más lento que lo planeado, o sus leads salen más caros. Con eso se decide '
           'si se le pasa plata de la reserva o de un concesionario que viene más barato, o si se le baja el objetivo '
           'del mes siguiente. <b>Qué se toca:</b> nada acá; el plan (cuota y costo por lead de cada marca) se arma '
           'una vez por mes en la planilla de presupuesto por concesionario.</p>\n')
    if not d:
        return cab + ('    <p class="section-note">Sin plan cargado para este mes. Cuando se cierre el presupuesto por '
                      'concesionario del mes, se carga y esta tabla se completa sola.</p>\n  </section>\n')
    nota = ('<p class="section-note">{}</p>'.format(esc(d['nota']))) if d['nota'] else ''
    tr = ''
    for f in d['filas']:
        tr += ('<tr><td>{c}<br><span class="note">{m}{esq}</span></td><td class="num">{pres}</td><td class="num">{inv}'
               '<br><span class="note">{ritmo}</span></td><td class="num">{leads} / {cuota}<br><span class="note">{proy}</span></td>'
               '<td class="num">{cplr}<br><span class="note">plan {cplp}</span></td>'
               '<td><span class="badge {cls}">{estado}</span></td></tr>').format(
            c=esc(f['concesionario']), m=esc(f['marca'] or ''),
            esq=(' · ' + esc(f['esquema'])) if f['esquema'] != 'Fee' else '',
            pres=money(f['pres']), inv=money(f['inv']),
            ritmo=('{:.0f}% de lo planeado a hoy'.format(f['ritmo'] * 100)) if f['ritmo'] is not None else '—',
            leads=num(f['leads']), cuota=num(f['cuota']),
            proy=('proyecta {}'.format(num(f['proy']))) if f['proy'] is not None else '',
            cplr=money(f['cpl_real']) if f['cpl_real'] else '—', cplp=money(f['cpl_plan']) if f['cpl_plan'] else '—',
            cls=f['cls'], estado=esc(f['estado']))
    return (cab + '    ' + nota + '\n    <p class="section-note">Día {dt:.0f} de {dtot:.0f} ({av:.0f}% del mes). '
            'Plan del mes: {tp} · invertido a hoy: {ti}.</p>\n'
            '    <div class="dash-table-wrap">\n      <table class="pulso-table">\n'
            '        <thead><tr><th>Concesionario</th><th class="num">Presupuesto del mes</th><th class="num">Invertido</th>'
            '<th class="num">Leads / cuota</th><th class="num">Costo por lead</th><th>Estado</th></tr></thead>\n'
            '        <tbody>{tr}</tbody>\n      </table>\n    </div>\n'
            '    <div class="legend"><span class="legend-item"><span class="badge bad">Rojo</span> proyecta menos del 90% de su cuota</span>'
            '<span class="legend-item"><span class="badge bad">No llega · falta inversión</span> no llega a la cuota y gasta menos de lo planeado: necesita más plata</span>'
            '<span class="legend-item"><span class="badge bad">No llega · leads caros</span> no llega a la cuota y sus leads salen más de 15% arriba del plan: revisar la campaña o bajar el objetivo</span>'
            '<span class="legend-item"><span class="badge warn">Amarillo</span> gasta 15% más rápido (de más) o más lento (de menos) que lo planeado, o su costo por lead está 15% arriba del plan</span>'
            '<span class="legend-item"><span class="badge ok">Verde</span> en línea con el plan</span></div>\n  </section>\n').format(
        dt=d['dias_trans'], dtot=d['dias_tot'], av=d['avance'] * 100, tp=money(d['total_pres']), ti=money(d['total_inv']), tr=tr)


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

    # 6 · 16/12 (pedido de BRUM): CPL objetivo y cuánto tiene que bajar. No van a sumar presupuesto, así que la
    # forma de llegar al objetivo es bajar el costo por lead. El valor va a salir del CRM; mientras tanto se puede
    # cargar en la pestaña "Presupuesto" (fila "CPL objetivo") o en presupuesto.json ("cpl_objetivo").
    meta_cpl = presupuesto_mes(presupuesto, now, 'cpl_objetivo')
    ref = ''
    if pres and objetivo and leads and cur and cur.get('leads') and cpl:
        tope = pres / (objetivo * cur['leads'] / leads)
        ref = 'Referencia calculada: con el presupuesto y el objetivo de leads del mes, el máximo sería {}.'.format(money(tope))
    if cpl is None:
        sig['cplobj'] = {'estado': 'nodata', 'texto': 'Sin dato', 'detalle': 'No se encontró el costo por lead del mes', 'contexto': ''}
    elif not meta_cpl:
        sig['cplobj'] = {'estado': 'nodata', 'texto': 'A definir', 'unidad': '', 'label': 'Falta el objetivo',
                         'detalle': 'Hoy el lead de pauta cuesta {}. Cuando BRUM defina el objetivo, acá se ve cuánto tiene que bajar en %.'.format(money(cpl)),
                         'contexto': ref}
    else:
        baja = (cpl - meta_cpl) / cpl * 100
        sig['cplobj'] = {'estado': 'ok' if baja <= 0 else ('warn' if cpl <= meta_cpl * 1.15 else 'bad'),
                         'texto': 'En objetivo' if baja <= 0 else 'Bajar ' + pct(baja, 0), 'unidad': '',
                         'detalle': 'Objetivo: {} por lead. Hoy: {}.'.format(money(meta_cpl), money(cpl)), 'contexto': ref}

    # 7 · 16/12 (pedido de BRUM): conversión de lead a venta de la pauta. Se lee en el último mes cerrado.
    bl = resumen_blocks(resumen_values)
    def conv(i):
        t = (bl.get(i % 12) or {}).get('total paid') or {}
        return (t['ventas'] / t['leads'] * 100, t['ventas'], t['leads']) if t.get('leads') and t.get('ventas') is not None else None
    ci, cc, ca = now.month - 2, conv(now.month - 2), conv(now.month - 3)
    cv = conv(now.month - 1)
    nm = lambda i: MESES[i % 12].lower()
    if cc:
        sig['conv'] = {'estado': 'nometa', 'label': 'Sin meta', 'texto': pct(cc[0], 2),
                       'detalle': '{} ventas de {} leads de pauta en {}{}'.format(num(cc[1]), num(cc[2]), nm(ci),
                                                                           '. En {} fue {}'.format(nm(ci - 1), pct(ca[0], 2)) if ca else ''),
                       'contexto': ('{} va {} ({} de {}), pero las ventas se cargan con demora. '.format(nm(now.month - 1).capitalize(), pct(cv[0], 2), num(cv[1]), num(cv[2])) if cv else '')
                                   + 'El detalle por canal está más abajo.'}
    else:
        sig['conv'] = {'estado': 'nodata', 'texto': 'Sin dato', 'detalle': 'No se encontró el mes cerrado en la pestaña Resumen', 'contexto': ''}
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

    vis = sig.get('visitas') or {'estado': 'nodata', 'texto': 'Sin dato', 'detalle': 'Faltan las visitas al sitio', 'contexto': ''}
    cards = [
        # 01/12: la tarjeta de objetivo de leads vive en la pestaña Comercial; acá queda la barra de avance.
        ('¿El lead pago está caro o barato?', money(sig['cpl']['valor']) if sig['cpl']['valor'] is not None else '—',
         'costo por lead de la pauta', sig['cpl'], delta('cpl_pauta', money, False)),
        ('¿Cuánto tiene que bajar el costo por lead?', sig['cplobj']['texto'], '', sig['cplobj'], ''),
        ('¿Cuántos leads se convierten en venta?', sig['conv']['texto'], 'de los leads de pauta compra', sig['conv'], ''),
        ('¿Cuántas visitas pagas al sitio dejan un lead?', vis['texto'], 'de las visitas deja sus datos', vis, ''),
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
        ).format(estado=s['estado'], titulo=esc(titulo), label=s.get('label') or ESTADO_LABELS[s['estado']], valor=esc(valor),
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


# =====================================================================================
# 11/12 (Agos): "Sitio web vs. formulario" (arriba de la pestaña Pauta) y vista "Sitio"
# (pestaña nueva del tablero, se abre con pauta.html#sitio). Todo lo de acá es opcional:
# si falta un archivo o algo falla, el bloque muestra "pendiente" y el resto del Pulso
# se genera igual (render_traspaso_y_sitio nunca lanza excepciones).
#
# Definiciones acordadas con Agos:
# - Sitio web = Google Ads + Meta Oportunidades + Remarketing + Tráfico al sitio.
#   Afuera: Filtrado de Leads y Orgánicas (no pasan por el sitio) y Campañas 1, 2 y 3 (BYD terminal).
# - Formulario = Meta Formulario Por Marca.
# - Inversión, leads y ventas: Excel de Lu. Remarketing y Tráfico al sitio no están en el Excel:
#   su inversión y sus visitas salen de Meta (meta_traffic.json / meta_prevmonth.json).
# - Sesiones, rebote y leads por canal: planilla de Tomás (pestañas GA4 *).
# - La venta se lee sobre el último mes cerrado (las del mes en curso se cargan con demora).
# - Etapa actual del traspaso: ETAPA_ACTUAL (se cambia a mano cuando se avanza).
# =====================================================================================

ETAPA_ACTUAL = 0
# 14/12 (Agos): etapa 1 según el plan de traspaso; la condición de la etapa 2 se define con Lu y Agustín.
ETAPAS = [
    ('0', 'Medir', 'Para pasar: cada lead del sitio con su origen y su venta visibles por canal'),
    ('1', 'Limpiar', 'Para pasar: CPL del sitio hasta 1,3 veces el de formulario y GA4 muestra los leads de Meta por campaña'),
    ('2', 'Primer tramo · 15%', 'Para pasar: el sitio trae igual o más leads de calidad (que continúan la conversación) que el formulario, y CPL del sitio hasta 1,3 veces'),
    ('3', 'Segundo tramo · 30%', 'Para pasar: la condición de la etapa 2, dos meses seguidos'),
    ('4', 'Sitio principal · 50% o más', 'Se confirma con la venta: de cada 100 leads del sitio, 4 a 5 compran (con 60 días para cerrar y al menos 150 leads)'),
]
# 14/12 (Nati/Agos): "Qué pasa con el lead". Los números salen de la pestaña Comercial ya publicada
# (comercial.html, que actualiza otra tarea con el panel de Smart y el Excel de Lu). Solo se lee: este
# script nunca escribe comercial.html ni comercial/. Si no se encuentra o cambió el formato, el bloque
# muestra "pendiente" con el link a Comercial y el resto del Pulso se genera igual.
def _post_lead_json():
    """comercial/resumen.json (lo publica Comercial desde el 15/12, version 1). None si no está o no sirve."""
    here = os.path.dirname(os.path.abspath(__file__))
    rutas = [os.path.join(here, 'comercial', 'resumen.json'), os.path.join(here, '..', 'comercial', 'resumen.json'),
             '/root/brum-pages-repo/comercial/resumen.json']
    ruta = next((r for r in rutas if os.path.exists(r)), None)
    if not ruta:
        return None
    try:
        d = json.load(open(ruta, encoding='utf-8'))
        if d.get('version') != 1:
            return None
        n = lambda v: num(v) if v is not None else '—'
        p = lambda v: (str(round(v)) + '%') if v is not None else '—'
        items = []
        at = d.get('atencion') or {}
        if at.get('compran_menos_30_dias'):
            items.append(('Atención', 'De {} personas que dijeron comprar en menos de 30 días ({}), solo {} escribieron a un asesor ({}). '
                          '{} tocaron el botón de WhatsApp y no escribieron, y {} no llegaron a WhatsApp (no dejaron su contacto).'.format(
                              n(at['compran_menos_30_dias']), d['semana']['texto'], n(at.get('escribieron')), p(at.get('pct_escribio')),
                              n(at.get('tocaron_no_escribieron')), n(at.get('sin_contactar')))))
        pt = ((d.get('pre_leads') or {}).get('por_tipo')) or {}
        co, ch = pt.get('consulta') or {}, pt.get('charla') or {}
        if co.get('pre_leads') or ch.get('pre_leads'):
            items.append(('De dónde vienen', '{} consultas desde la ficha de un auto ({} escribieron por WhatsApp, {}) y {} charlas con la IA '
                          '(solo {} pasaron a WhatsApp, {}).'.format(n(co.get('pre_leads')), n(co.get('escribieron')), p(co.get('pct_escribio')),
                                                                     n(ch.get('pre_leads')), n(ch.get('escribieron')), p(ch.get('pct_escribio')))))
        ho = d.get('hand_off') or {}
        if ho.get('enviados') is not None:
            items.append(('Hand off', '0 usos en la semana. La herramienta de Smart para pasar la charla a un asesor no la usa nadie.'
                          if not ho['enviados'] else '{} usos en la semana, sobre {} pre-leads.'.format(n(ho['enviados']), n(ho.get('pre_leads')))))
        nu = d.get('nutrir') or {}
        if nu.get('leads') is not None:
            items.append(('Para nutrir', '{} leads ({} de los pre-leads del {}) compran en 1 mes o más y hoy no tienen seguimiento.'.format(
                n(nu['leads']), p(nu.get('pct')), nu.get('texto', ''))))
        ve = d.get('ventas') or {}
        if ve.get('ventas') is not None:
            if ve.get('objetivo'):
                items.append(('Ventas', '{} de {} ({} del objetivo){}.'.format(n(ve['ventas']), n(ve['objetivo']), p(ve.get('pct_objetivo')),
                              ', cuando a esta altura del mes el ritmo pide ' + p(ve['ritmo_pide_pct']) if ve.get('ritmo_pide_pct') is not None else '')))
            else:
                items.append(('Ventas', '{} ventas registradas en el mes (todavía sin objetivo cargado).'.format(n(ve['ventas']))))
        if not items:
            return None
        return {'periodo': 'panel de Smart al ' + d['panel_al'] if d.get('panel_al') else 'pestaña Comercial', 'items': items}
    except Exception:
        return None


def leer_post_lead():
    # 15/12: primero comercial/resumen.json; si no está, se leen las tarjetas de comercial.html (como el 14/12).
    desde_json = _post_lead_json()
    if desde_json:
        return desde_json
    import re
    import html as _html
    here = os.path.dirname(os.path.abspath(__file__))
    rutas = [os.path.join(here, 'comercial.html'), os.path.join(here, '..', 'comercial.html'),
             '/root/brum-pages-repo/comercial.html']
    h = next((open(r, encoding='utf-8').read() for r in rutas if os.path.exists(r)), None)
    if not h:
        return None
    def texto(fr):
        return re.sub(r'\s+', ' ', _html.unescape(re.sub(r'<[^>]+>', ' ', fr))).strip()
    def card(titulo):
        i = h.find('<span class="sig-title">' + titulo)
        if i < 0:
            return None
        j = h.find('<div class="sig-card', i + 1)
        return texto(h[i:j if j > 0 else i + 3000])
    n = r'(\d[\d.]*)'
    items = []
    try:
        at = card('¿Atendemos a los que quieren comprar?')
        m1 = re.search(n + r' de ' + n + r' personas que dijeron comprar en menos de 30 días \(([^)]*)\)', at or '')
        m2 = re.search(n + r' tocaron el botón de WhatsApp y no escribieron · ' + n + r' (?:sin contactar|no llegaron a WhatsApp)', at or '')
        m3 = re.search(r'(\d+%) de los compradores', at or '')
        if m1 and m2 and m3:
            items.append(('Atención', 'De {} personas que dijeron comprar en menos de 30 días ({}), solo {} escribieron a un asesor ({}). '
                          '{} tocaron el botón de WhatsApp y no escribieron, y {} no llegaron a WhatsApp (no dejaron su contacto).'.format(
                              m1.group(2), m1.group(3), m1.group(1), m3.group(1), m2.group(1), m2.group(2))))
        ho = card('¿Usamos el hand off del panel?')
        m = re.search(r'¿Usamos el hand off del panel\? \S+(?: \S+)? ' + n + r' hand off enviados en la semana Sobre ' + n + ' charlas', ho or '')
        if m:
            items.append(('Hand off', ('0 usos en la semana. La herramienta de Smart para pasar la charla a un asesor no la usa nadie.'
                                       if m.group(1) == '0' else '{} usos en la semana, sobre {} charlas.'.format(m.group(1), m.group(2)))))
        i = h.find('Leads para nutrir</h2>')
        nu = texto(h[i:i + 1500]) if i >= 0 else ''
        m = re.search(r'Compran en 1 mes o más ' + n + r' (\d+%) de ' + n + r' charlas · ([\d/]+ al [\d/]+)', nu)
        if m:
            items.append(('Para nutrir', '{} leads ({} de las charlas del {}) compran en 1 mes o más y hoy no tienen seguimiento.'.format(
                m.group(1), m.group(2), m.group(4))))
        ve = card('¿Vendemos lo que esperábamos?')
        m = re.search(r'esperábamos\? \S+(?: \S+)? ' + n + r' ventas de ' + n + r' (\d+%) del objetivo(?:; a esta altura del mes el ritmo pide (\d+%))?', ve or '')
        if m:
            items.append(('Ventas', '{} de {} ({} del objetivo){}.'.format(m.group(1), m.group(2), m.group(3),
                          ', cuando a esta altura del mes el ritmo pide ' + m.group(4) if m.group(4) else '')))
        else:
            vr = card('Ventas registradas')
            m = re.search(r'Ventas registradas \S+(?: \S+)? ' + n, vr or '')
            if m:
                items.append(('Ventas', '{} ventas registradas en el mes (todavía sin objetivo cargado).'.format(m.group(1))))
    except Exception:
        return None
    m = re.search(r'panel al (\d\d/\d\d)', h)
    if not items:
        return None
    return {'periodo': 'panel de Smart al ' + m.group(1) if m else 'pestaña Comercial', 'items': items}
LIMITE_RATIO = 1.3
# 15/12 (Agustín + Agos): la conversión de lead a venta del sitio de 4 a 5% es la meta final (etapa 4), no la
# condición de cada etapa: las ventas llegan tarde, no todas se informan y son pocas por mes. Las etapas 2 y 3
# se miden con la proporción de leads de calidad (los que continúan la conversación), cuando Smart la mande.
CONV_VENTA_OBJ = 4.0
REMARKETING_NAMES = ['Remarketing']
TRAFICO_SITIO_NAMES = ['Tráfico al Sitio']
META_SOURCES = {'fb', 'ig', 'an', 'wa', 'th', 'facebook', 'instagram', 'meta', '{{site_source_name}}',
                'fb-sitelink', 'facebook-sitelink', 'ig-sitelink'}


def _ts_val(x):
    """amount_spent puede venir como {'value': '123'} o como número/texto."""
    if isinstance(x, dict):
        x = x.get('value')
    try:
        return float(x)
    except (TypeError, ValueError):
        return 0.0


def _ts_meta_por_campana(raw):
    """[{name, amount_spent, link_click, landing_page_view}] -> {nombre: {gasto, clics, lpv}} (suma por nombre)."""
    if isinstance(raw, dict):
        raw = raw.get('ad_entities') or raw.get('data') or []
    if isinstance(raw, str):
        try:
            raw = json.loads(raw)
        except ValueError:
            raw = []
    out = {}
    for r in raw or []:
        n = (r.get('name') or '').strip()
        d = out.setdefault(n, {'gasto': 0.0, 'clics': 0.0, 'lpv': 0.0})
        d['gasto'] += _ts_val(r.get('amount_spent'))
        d['clics'] += _ts_val(r.get('link_click'))
        d['lpv'] += _ts_val(r.get('landing_page_view'))
    return out


def _ts_sum(camp, nombres=None, pred=None):
    tot = {'gasto': 0.0, 'clics': 0.0, 'lpv': 0.0}
    for n, d in camp.items():
        if (nombres and n in nombres) or (pred and pred(n)):
            for k in tot:
                tot[k] += d[k]
    return tot


def _ts_tabla(values):
    """Pestaña de Tomás -> lista de dicts por encabezado (minúsculas, sin acentos)."""
    if not values or len(values) < 2:
        return []
    def norm(h):
        h = str(h or '').strip().lower()
        for a, b in (('á', 'a'), ('é', 'e'), ('í', 'i'), ('ó', 'o'), ('ú', 'u'), ('ñ', 'n')):
            h = h.replace(a, b)
        return h
    head = [norm(h) for h in values[0]]
    rows = []
    for v in values[1:]:
        if not v or not any(str(c).strip() for c in v):
            continue
        rows.append({head[i]: (v[i] if i < len(v) else '') for i in range(len(head))})
    return rows


def _ts_col(row, *claves):
    for k in claves:
        for h, v in row.items():
            if h.startswith(k):
                return v
    return ''


def _ts_mes(row):
    return str(_ts_col(row, 'mes')).strip()[:6]


def _ts_grupo(fuente, canal=''):
    """Clasifica 'fuente / medio' (y el canal de GA4 si está) en los grupos del tablero."""
    fm = str(fuente or '').strip().lower()
    src, _, med = fm.partition(' / ')
    canal = str(canal or '').strip().lower()
    if 'unassigned' in fm or fm in ('(not set)', '(not set) / (not set)', '') and canal in ('unassigned', ''):
        return 'sin'
    if src == 'google' and med in ('cpc', 'ppc', 'paid'):
        return 'google'
    if src in META_SOURCES and (med.startswith('paid') or med in ('cpc', 'ppc')):
        return 'an' if src == 'an' else 'meta'
    if canal == 'organic search' or med == 'organic':
        return 'org'
    if canal == 'direct' or fm == '(direct) / (none)':
        return 'dir'
    if canal in ('organic social', 'organic shopping', 'organic video') or src in ('l.instagram.com', 'instagram.com', 'l.facebook.com', 'm.facebook.com', 'facebook.com', 'lm.facebook.com', 'ig') and med in ('referral', 'social'):
        return 'redes'
    if canal == 'ai assistant' or med == 'ai-assistant':
        return 'ia'
    if canal == 'unassigned':
        return 'sin'
    return 'otros'


GRUPOS_CANAL = [('google', 'Google pago', 'w'), ('meta', 'Meta pago · Facebook, Instagram y WhatsApp', 'w'),
                ('an', 'Meta pago · Audience Network', 'w'), ('org', 'Buscadores orgánicos', ''),
                ('dir', 'Directo', ''), ('redes', 'Redes orgánicas', ''), ('ia', 'Asistentes de IA (ChatGPT, Gemini)', ''),
                ('sin', 'Sin asignar', 'u'), ('otros', 'Otros', '')]


def _ts_canales_mes(canales, eventos, mes):
    g = {k: {'ses': 0.0, 'eng': 0.0, 'users': 0.0, 'leads': 0.0} for k, _, _ in GRUPOS_CANAL}
    for r in canales:
        if _ts_mes(r) != mes:
            continue
        k = _ts_grupo(_ts_col(r, 'fuente'), _ts_col(r, 'canal'))
        g[k]['ses'] += parse_num(r.get('sesiones')) or 0
        g[k]['eng'] += parse_num(_ts_col(r, 'sesiones con')) or 0
        g[k]['users'] += parse_num(_ts_col(r, 'usuarios')) or 0
    for r in eventos:
        if _ts_mes(r) != mes or str(_ts_col(r, 'evento')).strip() != 'brum_lead_crm':
            continue
        k = _ts_grupo(_ts_col(r, 'fuente'))
        g[k]['leads'] += parse_num(_ts_col(r, 'cantidad')) or 0
    return g


NO_SET = ('', '(not set)', 'not set', '(none)')


def _ts_recorrido(eventos, mes):
    """Pasos de Catálogo y Recomendador desde "GA4 Eventos" (Smart, 14/12):
    - WhatsApp del catálogo = brum_unidad_whatsapp (botón de la ficha de una unidad);
      WhatsApp del recomendador = brum_chat_whatsapp (sale del chat).
    - Leads: se separan con la columna "Recorrido" (catalogo | recomendador), que existe desde el 14/12.
      Lo que llega sin recorrido no se asigna. None = todavía no hay dato."""
    ev = {}
    lead = {'cat': 0, 'rec': 0}
    hay_rec = False
    for r in eventos:
        if _ts_mes(r) != mes:
            continue
        n = str(_ts_col(r, 'evento')).strip()
        c = parse_num(_ts_col(r, 'cantidad')) or 0
        p = str(_ts_col(r, 'pagina')).strip()
        if n == 'brum_chat_inicio' and p and p not in NO_SET and not p.startswith('/recomendador'):
            n = 'brum_chat_inicio_otra'
        ev[n] = ev.get(n, 0) + c
        if n == 'brum_lead_crm':
            rc = str(_ts_col(r, 'recorrido')).strip().lower()
            if rc not in NO_SET:
                hay_rec = True
                lead['rec' if rc.startswith('recomend') else 'cat'] += c
    v = lambda n: ev.get(n)
    return {'verauto': v('brum_ver_auto'), 'chatini': v('brum_chat_inicio'),
            'wacat': v('brum_unidad_whatsapp'), 'warec': v('brum_chat_whatsapp'),
            'leadcat': lead['cat'] if hay_rec else None, 'leadrec': lead['rec'] if hay_rec else None}


def _ts_mes_ant(y, m):
    return (y - 1, 12) if m == 1 else (y, m - 1)


def render_opo_anuncios(now):
    """16/12 (pedido de Lu): pestaña "Oportunidades por anuncio" de su Excel, por marca y con el detalle de cada anuncio."""
    tit = '<section class="ts-sec"><h2>Oportunidades por anuncio</h2>'
    pend = (tit + '<div class="ts-pend"><b>Pendiente de datos.</b> Cuánto gastó y cuántos leads reales trajo cada anuncio de Oportunidades.'
            '<span>Se completa con la pestaña "Oportunidades por anuncio" del Excel de Lu.</span></div></section>')
    try:
        filas = load_optional('opo_anuncios_values.json', [])
        h = next((i for i, r in enumerate(filas) if r and str(r[0]).strip().lower().startswith('conjunto')), None)
        if h is None:
            return pend
        marcas, cur = [], None
        for r in filas[h + 1:]:
            r = [str(x).strip() for x in r] + [''] * (9 - len(r))
            if r[0].upper() == 'TOTAL':
                break
            d = {'inv': parse_num(r[4]) or 0, 'meta': parse_num(r[5]) or 0, 'real': parse_num(r[6]) or 0}
            if r[0]:
                cur = dict(d, nombre=r[0], ads=[])
                marcas.append(cur)
            elif r[1] and cur is not None:
                cur['ads'].append(dict(d, nombre=r[1], estado=r[3]))
        marcas = [m for m in marcas if m['inv'] > 0]
        if not marcas:
            return pend
        inv, real = sum(m['inv'] for m in marcas), sum(m['real'] for m in marcas)
        prom = inv / real if real else None
        cpl = lambda x: x['inv'] / x['real'] if x['real'] else None
        marcas.sort(key=lambda m: (cpl(m) is None, cpl(m) or 0, -m['inv']))
        tope = max([cpl(m) for m in marcas if cpl(m)] or [1])
        def color(x):
            c = cpl(x)
            if c is None or prom is None:
                return 'var(--s-bad)'
            return 'var(--s-ok)' if c <= prom else 'var(--s-warn)' if c <= prom * 1.3 else 'var(--s-bad)'
        def plural(n):
            return '{} lead{}'.format(num(n), '' if n == 1 else 's')
        cuerpo = ''
        for m in marcas:
            c = cpl(m)
            barra = ('<span class="ts-track"><span class="ts-bar" style="width:{:.0f}%;background:{}"></span></span>'.format(c / tope * 100, color(m))
                     if c else '<span class="oa-sin">Gastó y no trajo leads</span>')
            ads = ''
            for a in sorted(m['ads'], key=lambda a: -a['inv']):
                if a['inv'] < 1:
                    continue
                ads += '<tr><td style="white-space:normal">{}</td><td>{}</td><td class="num">{}</td><td class="num">{}</td><td class="num">{}</td><td class="num">{}</td></tr>'.format(
                    esc(a['nombre']), esc(a['estado']), money(a['inv']), num(a['meta']), num(a['real']), money(cpl(a)) if cpl(a) else 'Sin leads')
            cuerpo += ('<details class="oa"><summary><span class="oa-m">{}</span>{}<span class="num"><b>{}</b></span><span class="num oa-s">{} · {}</span></summary>'
                       '<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Anuncio</th><th>Estado</th><th class="num">Inversión</th><th class="num">Leads según Meta</th>'
                       '<th class="num">Leads reales</th><th class="num">Costo por lead real</th></tr></thead><tbody>{}</tbody></table></div></details>').format(
                           esc(m['nombre']), barra, money(c) if c else '—', plural(m['real']), money_m(m['inv']) if m['inv'] >= 1e6 else money(m['inv']), ads)
        con = [m for m in marcas if cpl(m)]
        ads = [(m, a) for m in marcas for a in m['ads']]
        sin = [(m, a) for m, a in ads if not a['real'] and a['inv'] >= 1]
        gsin = sum(a['inv'] for _, a in sin)
        mayor = max(sin, key=lambda t: t[1]['inv']) if sin else None
        res = '<p class="ts-do"><b>Más barato:</b> {} ({} por lead). <b>Más caro:</b> {} ({}).'.format(esc(con[0]['nombre']), money(cpl(con[0])), esc(con[-1]['nombre']), money(cpl(con[-1]))) if con else '<p class="ts-do">'
        if sin:
            res += ' <b>Anuncios sin leads reales:</b> {} de {}, con {} gastados ({} del total). El que más gastó: {}, de {} ({}).'.format(
                len(sin), sum(1 for _, a in ads if a['inv'] >= 1), money(gsin), pct(gsin / inv * 100, 0), esc(mayor[1]['nombre']), esc(mayor[0]['nombre']), money(mayor[1]['inv']))
        res += '</p>'
        per = re.search(r'del (\d{1,2}/\d{1,2})/\d{4} al (\d{1,2}/\d{1,2}/\d{4})', ' '.join(str(x) for r in filas[:h] for x in r))
        sub = 'Campaña "Oportunidades en el sitio web"{}: {} invertidos, {} reales, {} por lead. Tocá una marca para ver sus anuncios.'.format(
            ', del {} al {}'.format(per[1], per[2]) if per else '', money(inv), plural(real), money(prom) if prom else '—')
        return (tit + '<p class="section-note">' + sub + '</p>' + res
                + '<div class="ts-panel" style="margin-top:12px"><div class="ts-lab" style="margin-bottom:8px">Costo por lead real de cada marca</div>' + cuerpo + '</div>'
                + '<div class="note"><b>Cómo leer este gráfico</b><ul style="margin:6px 0 0;padding-left:18px">'
                  '<li>Barra más corta, lead más barato. Verde: igual o por debajo del promedio de la campaña. Amarillo: hasta 30% más caro. Rojo: más de 30% más caro.</li>'
                  '<li>"Leads reales" son los que llegaron al CRM desde ese anuncio. Pueden no coincidir con los que informa Meta.</li>'
                  '<li>La mayoría de las marcas tiene menos de 10 leads: un lead más o menos cambia mucho el costo.</li>'
                  '<li>"Copia" es otra versión del mismo anuncio.</li></ul>Fuente: Excel de Lu, pestaña "Oportunidades por anuncio".</div></section>')
    except Exception:  # nunca romper la solapa por este bloque
        return pend


TS_V = {}  # vistas 'cerrado' y 'curso' del bloque Sitio vs. formulario, para reusar sus números en Pauta


def render_traspaso_y_sitio(excel_values, resumen_values, now, mes_cerrado, updated_at):
    try:
        return _render_traspaso_y_sitio(excel_values, resumen_values, now, mes_cerrado, updated_at)
    except Exception as e:  # nunca romper el Pulso por este bloque
        aviso = ('<section class="ts-wrap"><p class="note warn-note">El bloque "Sitio web vs. formulario" no se pudo '
                 'armar hoy ({}). El resto del tablero está actualizado.</p></section>').format(esc(type(e).__name__))
        # sin TS_CSS la página no sabe separar las solapas: se manda junto con el aviso
        return TS_CSS, ('<div id="vista-traspaso">' + aviso + '</div><div id="vista-sitio">' + aviso + '</div>'
                        '<script>(function(){' + TS_MODO_JS + '})();</script>')


def _render_traspaso_y_sitio(excel_values, resumen_values, now, mes_cerrado, updated_at):
    blocks = resumen_blocks(resumen_values)
    y, m = now.year, now.month
    yp, mp = _ts_mes_ant(y, m)
    mes_cur, mes_prev = '%d%02d' % (y, m), '%d%02d' % (yp, mp)
    total_xl = next((r for r in excel_values[4:] if r and r[0] == 'TOTAL'), None) or []

    def xl(i):
        return (parse_num(total_xl[i]) if i < len(total_xl) else None) or 0

    def rs(mi, key, campo):
        b = blocks.get(mi) or {}
        return ((b.get(key) or {}).get(campo)) or 0

    camp_cur = _ts_meta_por_campana(load_optional('meta_traffic.json', []))
    camp_prev = _ts_meta_por_campana(load_optional('meta_prevmonth.json', []))
    placement = load_optional('meta_placement.json', [])
    canales = _ts_tabla(load_optional('ga4_canales.json', []))
    eventos = _ts_tabla(load_optional('ga4_eventos.json', []))
    paginas = _ts_tabla(load_optional('ga4_paginas.json', []))
    llegadas = _ts_tabla(load_optional('ga4_llegadas.json', []))
    # 16/12: "GA4 Navegación" pasa las 20.000 filas y viene ordenada por mes: el mes en curso queda al final.
    # Las filas que siguen se leen en tandas de 20.000: ga4_navegacion_2.json, ga4_navegacion_3.json, …
    nav_tandas = [load_optional('ga4_navegacion.json', [])]
    while len(nav_tandas) < 12:
        t = load_optional('ga4_navegacion_{}.json'.format(len(nav_tandas) + 1), [])
        if not t:
            break
        nav_tandas.append(t)
    navegacion = _ts_tabla([f for t in nav_tandas for f in t])
    no_ficha = ('/marcas/', '/herramientas', '/notas', '/panel', '/videos', '/buscar', '/recomendador')

    def es_ficha(p):
        p = str(p or '').strip().split('?')[0]
        return p.count('/') == 2 and not p.startswith(no_ficha)

    PUERTAS = ('Home', 'Ficha de un auto', 'Buscador', 'Página de marca', 'Otras puertas')

    def puerta(pag):
        if pag in ('', '/'):
            return 'Home'
        if es_ficha(pag):
            return 'Ficha de un auto'
        return 'Buscador' if pag.startswith('/buscar') else 'Página de marca' if pag.startswith('/marcas/') else 'Otras puertas'

    acciones = _ts_tabla(load_optional('ga4_llegadas_acciones.json', []))
    PAUTA = ('google', 'meta', 'an')

    def es_pauta(fuente, canal):
        if str(fuente or '').strip():
            return _ts_grupo(fuente, canal) in PAUTA
        return str(canal or '').strip().lower().startswith('paid')

    def ruta(mes, gc):
        """Ruta del visitante: visitas -> se quedaron -> puerta de entrada -> desde la home -> qué hicieron.
        Puerta de entrada sale de "GA4 Llegadas"; desde la home, de "GA4 Navegación". None = pendiente."""
        out = {}
        for modo in ('todos', 'pauta'):
            sel = (lambda f, c: True) if modo == 'todos' else es_pauta
            gsel = (lambda k: True) if modo == 'todos' else (lambda k: k in PAUTA)
            ses = sum(v['ses'] for k, v in gc.items() if gsel(k))
            eng = sum(v['eng'] for k, v in gc.items() if gsel(k))
            lead = sum(v['leads'] for k, v in gc.items() if gsel(k))
            wa = ver = 0
            hay_ver = False
            for r in eventos:
                if _ts_mes(r) != mes or not sel(_ts_col(r, 'fuente'), _ts_col(r, 'canal')):
                    continue
                n = str(_ts_col(r, 'evento')).strip()
                c = parse_num(_ts_col(r, 'cantidad')) or 0
                if n in ('brum_whatsapp', 'brum_chat_whatsapp', 'brum_unidad_whatsapp'):
                    wa += c
                elif n == 'brum_ver_auto':
                    ver += c
                    hay_ver = True
            ent = hizo = None
            lr = [r for r in llegadas if _ts_mes(r) == mes]
            if lr:
                e = {k: 0 for k in PUERTAS}
                vis = {k: 0 for k in PUERTAS}
                for r in lr:
                    if not sel(_ts_col(r, 'fuente'), _ts_col(r, 'canal')):
                        continue
                    pag = str(_ts_col(r, 'pagina')).strip().split('?')[0]
                    v = parse_num(_ts_col(r, 'sesiones con')) if any(h.startswith('sesiones con') for h in r) else parse_num(_ts_col(r, 'sesiones'))
                    e[puerta(pag)] += v or 0
                    vis[puerta(pag)] += parse_num(_ts_col(r, 'sesiones')) or 0
                ent = [[k, e[k]] for k in PUERTAS if e[k]]
                # 16/12 (pedido de Agos): qué hicieron según por dónde entraron ("GA4 Llegadas y acciones")
                ar = [r for r in acciones if _ts_mes(r) == mes]
                if ar:
                    ac = {k: [0, 0, 0] for k in PUERTAS}
                    for r in ar:
                        i = {'brum_ver_auto': 0, 'brum_unidad_whatsapp': 1, 'brum_chat_whatsapp': 1, 'brum_lead_crm': 2}.get(str(_ts_col(r, 'evento', 'nombre')).strip())
                        if i is None or not sel(_ts_col(r, 'fuente'), _ts_col(r, 'canal')):
                            continue
                        ac[puerta(str(_ts_col(r, 'pagina')).strip().split('?')[0])][i] += parse_num(_ts_col(r, 'sesiones')) or 0
                    hizo = [[k, vis[k]] + ac[k] for k in PUERTAS if vis[k]]
            nav = None
            nr = [r for r in navegacion if _ts_mes(r) == mes]
            if nr:
                dest = {}
                for r in nr:
                    if not sel('', _ts_col(r, 'canal')):
                        continue
                    ref = str(_ts_col(r, 'pagina anterior')).strip()
                    if '://' in ref:
                        ref = '/' + ref.split('://', 1)[1].partition('/')[2]
                    if ref.split('?')[0] not in ('', '/'):
                        continue
                    pag = str(r.get('pagina', '')).strip().split('?')[0]
                    if pag in ('', '/'):
                        continue
                    g = ('Buscador' if pag.startswith('/buscar') else 'Recomendador IA' if pag.startswith('/recomendador')
                         else 'Una ficha de auto' if es_ficha(pag) else 'Página de marca' if pag.startswith('/marcas/')
                         else 'Herramientas' if pag.startswith('/herramientas') else 'Otras páginas')
                    dest[g] = dest.get(g, 0) + (parse_num(_ts_col(r, 'vistas')) or 0)
                orden = ['Buscador', 'Una ficha de auto', 'Recomendador IA', 'Página de marca', 'Herramientas', 'Otras páginas']
                nav = [[g, dest[g]] for g in orden if dest.get(g)]
            out[modo] = {'ses': ses, 'eng': eng, 'ent': ent, 'hizo': hizo, 'nav': nav, 'wa': wa, 'lead': lead,
                         'ver': ver if hay_ver else None}
        return out

    def ficha_directa(mes):
        # Visitas que entran directo a la ficha de un auto (página de llegada = ficha), sin pasar por el buscador.
        rows = [r for r in llegadas if _ts_mes(r) == mes]
        if not rows:
            return None
        return sum(parse_num(_ts_col(r, 'sesiones')) or 0 for r in rows if es_ficha(_ts_col(r, 'pagina')))

    def trafico_sitio(mes):
        # 16/12: la campaña "Tráfico al sitio" llega a GA4 como "facebook / cpc" (utm trafico_al_sitio)
        fs = [r for r in canales if _ts_mes(r) == mes and str(_ts_col(r, 'fuente')).strip().lower() == 'facebook / cpc']
        return [sum(parse_num(_ts_col(r, 'sesiones')) or 0 for r in fs), sum(parse_num(_ts_col(r, 'sesiones con')) or 0 for r in fs)]

    def vista(cur):
        mi = m - 1 if cur else mp - 1
        camp = camp_cur if cur else camp_prev
        mes = mes_cur if cur else mes_prev
        if cur:
            g_inv, g_leads, o_inv, o_leads, f_inv, f_leads = xl(21), xl(20), xl(28), xl(27), xl(35), xl(34)
        else:
            g_inv, g_leads = rs(mi, 'google ads', 'inv'), rs(mi, 'google ads', 'leads')
            o_inv, o_leads = rs(mi, 'meta oportunidades', 'inv'), rs(mi, 'meta oportunidades', 'leads')
            f_inv, f_leads = rs(mi, 'meta formulario', 'inv'), rs(mi, 'meta formulario', 'leads')
        g_v, o_v, f_v = rs(mi, 'google ads', 'ventas'), rs(mi, 'meta oportunidades', 'ventas'), rs(mi, 'meta formulario', 'ventas')
        rem = _ts_sum(camp, REMARKETING_NAMES)
        tra = _ts_sum(camp, TRAFICO_SITIO_NAMES)
        opo = _ts_sum(camp, pred=_es_oportunidades_real)
        frm = _ts_sum(camp, FORMULARIO_NAMES)
        gc = _ts_canales_mes(canales, eventos, mes)
        ses_tot = sum(v['ses'] for v in gc.values())
        ses_pauta = gc['google']['ses'] + gc['meta']['ses'] + gc['an']['ses']
        # 14/12: visitas de pauta = mismo total que la tabla por campaña (Google: sesiones GA4; Meta: visitas
        # a la página que registra Meta, porque GA4 no separa Meta por campaña).
        visitas = gc['google']['ses'] + opo['lpv'] + rem['lpv'] + tra['lpv']
        # 15/12 (Lu): el Excel separa Remarketing y Tráfico al sitio (columnas al final de INV x CONCE y filas
        # propias en Resumen) y Oportunidades cuenta solo la campaña "Oportunidades en el sitio web". Si el
        # Excel los trae, inversión, leads y ventas salen del Excel; si no (meses viejos), la inversión sale de Meta
        # y los leads de Remarketing vienen sumados en Oportunidades.
        if cur:
            sep = len(total_xl) > 55
            r_inv, r_leads, t_inv, t_leads = (xl(51), xl(50), xl(55), xl(54)) if sep else (0, 0, 0, 0)
        else:
            sep = 'meta remarketing' in (blocks.get(mi) or {})
            r_inv, r_leads = rs(mi, 'meta remarketing', 'inv'), rs(mi, 'meta remarketing', 'leads')
            t_inv, t_leads = rs(mi, 'meta tráfico al sitio', 'inv'), rs(mi, 'meta tráfico al sitio', 'leads')
        r_v, t_v = rs(mi, 'meta remarketing', 'ventas'), rs(mi, 'meta tráfico al sitio', 'ventas')
        if not sep:
            r_inv, r_leads, r_v, t_inv, t_leads, t_v = rem['gasto'], 0, 0, tra['gasto'], 0, 0
        web = {'inv': g_inv + o_inv + r_inv + t_inv, 'leads': g_leads + o_leads + r_leads + t_leads,
               'ventas': g_v + o_v + r_v + t_v,
               'ses': ses_tot, 'pauta': visitas or None,
               'ga4leads': gc['google']['leads'] + gc['meta']['leads'] + gc['an']['leads']}
        form = {'inv': f_inv, 'leads': f_leads, 'ventas': f_v, 'clics': frm['clics']}
        campanas = [['Google Ads', g_inv, gc['google']['ses'], g_leads, g_v, '']]
        if sep:
            campanas.append(['Meta Oportunidades', o_inv, opo['lpv'], o_leads, o_v, ''])
        else:
            # Meses viejos: el Excel sumaba los leads de Remarketing a Oportunidades, así que van en una fila.
            campanas.append(['Meta Oportunidades + Remarketing' if r_inv else 'Meta Oportunidades',
                             o_inv + r_inv, opo['lpv'] + rem['lpv'], o_leads, o_v,
                             'Juntas porque ese mes el Excel sumaba los leads de Remarketing a Oportunidades' if r_inv else ''])
        if cur:
            an = _ts_sum(_ts_meta_por_campana([r for r in (placement if isinstance(placement, list) else [])
                                               if r.get('publisher_platform') == 'audience_network'
                                               and _es_oportunidades_real(r.get('name') or '')]), pred=lambda n: True)
            if an['gasto'] > 0:
                campanas.append(['· de esto, Audience Network', an['gasto'], an['lpv'], None, None,
                                 'Gasto y visitas de Meta: {} del gasto de Oportunidades'.format(pct(an['gasto'] / opo['gasto'] * 100 if opo['gasto'] else 0, 0))])
        if sep and r_inv:
            campanas.append(['Meta Remarketing', r_inv, rem['lpv'], r_leads, r_v, ''])
        if t_inv:
            campanas.append(['Tráfico al sitio', t_inv, tra['lpv'], t_leads if sep else None, t_v if sep else None,
                             'Objetivo visitas: casi no deja leads' if sep else 'Objetivo visitas: sin leads registrados'])
        canal_rows = [[lab, gc[k]['ses'], gc[k]['leads'], kind, gc[k]['eng']] for k, lab, kind in GRUPOS_CANAL if gc[k]['ses'] or gc[k]['leads']]
        pg = {}
        for r in paginas:
            if _ts_mes(r) != mes:
                continue
            pg[str(_ts_col(r, 'pagina')).strip()] = (parse_num(_ts_col(r, 'usuarios')) or 0, parse_num(_ts_col(r, 'eventos')) or 0)
        fichas = [(p, u) for p, (u, _) in pg.items() if es_ficha(p)]
        top_ficha = max(fichas, key=lambda x: x[1]) if fichas else None
        partes = [['Home', pg.get('/', (0, 0))[0]], ['Buscador del catálogo', pg.get('/buscar', (0, 0))[0]],
                  ['Calculadora de patentamiento', pg.get('/herramientas/patentamiento', (0, 0))[0]],
                  ['Recomendador IA', pg.get('/recomendador', (0, 0))[0]],
                  ['Patente anual', pg.get('/herramientas/patente-anual', (0, 0))[0]]]
        if top_ficha:
            partes.append(['Ficha más vista: ' + top_ficha[0].strip('/').replace('/', ' ').replace('-', ' '), top_ficha[1]])
        partes = [p for p in partes if p[1]]
        partes.sort(key=lambda p: -p[1])
        eng_tot = sum(v['eng'] for v in gc.values())
        users_tot = sum(v['users'] for v in gc.values())
        sin_origen = (gc['sin']['leads'], sum(v['leads'] for v in gc.values()))
        nombre_mes = MESES[mi].capitalize()
        if cur:
            label = ('{} · cierre'.format(nombre_mes) if mes_cerrado else '{} · al {}'.format(nombre_mes, now.strftime('%d/%m')))
        else:
            label = '{} · mes cerrado'.format(nombre_mes)
        return {'label': label, 'web': web, 'form': form, 'camp': campanas, 'canales': canal_rows,
                'who': {'users': users_tot, 'ses': ses_tot, 'eng': eng_tot, 'parts': partes},
                'rec': dict({'cat': pg.get('/buscar', (0, 0))[0], 'recu': pg.get('/recomendador', (0, 0))[0],
                             'reck': pg.get('/recomendador', (0, 0))[1], 'fichadir': ficha_directa(mes)},
                            **_ts_recorrido(eventos, mes)),
                'sin_origen': sin_origen, 'mes': mes, 'tras': trafico_sitio(mes), 'cerrado': not cur, 'ruta': ruta(mes, gc)}

    V = {'cerrado': vista(False), 'curso': vista(True)}
    # Eventos de calidad que devuelve el CRM (si la planilla de Tomás los trae)
    calidad = [r for r in eventos if str(_ts_col(r, 'evento')).strip() in ('qualify_lead', 'close_convert_lead', 'purchase')]
    calidad_n = sum(parse_num(_ts_col(r, 'cantidad')) or 0 for r in calidad)

    def ratio(a, b):
        return (a / b) if a and b else None

    cur, prev = V['curso'], V['cerrado']
    cpl_r = ratio(cur['web']['inv'] / cur['web']['leads'] if cur['web']['leads'] else None,
                  cur['form']['inv'] / cur['form']['leads'] if cur['form']['leads'] else None)
    cpv_r = ratio(prev['web']['inv'] / prev['web']['ventas'] if prev['web']['ventas'] else None,
                  prev['form']['inv'] / prev['form']['ventas'] if prev['form']['ventas'] else None)
    so_n, so_t = cur['sin_origen']
    so_p = so_n / so_t * 100 if so_t else None

    conv_w = prev['web']['ventas'] / prev['web']['leads'] * 100 if prev['web']['leads'] else None
    conv_f = prev['form']['ventas'] / prev['form']['leads'] * 100 if prev['form']['leads'] else None

    def estado_conv(c):
        if c is None:
            return 'nd'
        return 'ok' if c >= CONV_VENTA_OBJ else ('warn' if c >= CONV_VENTA_OBJ * 0.75 else 'bad')

    def estado_ratio(r):
        if r is None:
            return 'nd'
        return 'ok' if r <= LIMITE_RATIO else ('warn' if r <= LIMITE_RATIO * 1.1 else 'bad')

    def fx(r):
        return (f'{r:.2f}'.replace('.', ',') + '×') if r is not None else '—'
    gate = [
        {'s': 'nd' if so_p is None else ('ok' if so_p < 10 else 'bad'), 't': 'Leads del sitio sin origen en GA4',
         'd': ('{} de {} leads llegan como "(unassigned imported)" o "(not set)". Depende de Smart'.format(num(so_n), num(so_t))
               if so_t else 'Sin datos de GA4 en la planilla de Tomás'),
         'v': pct(so_p, 0) if so_p is not None else '—', 'o': 'objetivo: menos de 10%'},
        {'s': 'ok' if calidad_n else ('bad' if any(str(_ts_col(r, 'evento')).strip() for r in eventos) else 'nd'),
         't': 'El CRM devuelve a GA4 la calificación y la venta de cada lead',
         'd': ('qualify_lead, close_convert_lead y purchase: {} registros. Depende de Smart'.format(num(calidad_n))),
         'v': 'Sí' if calidad_n else 'No', 'o': 'objetivo: sí'},
        {'s': 'nd', 't': 'Los leads de GA4 y los del Excel de Lu coinciden por canal',
         'd': 'Se puede medir cuando los leads lleguen con su origen', 'v': '—', 'o': 'objetivo: menos de 15% de diferencia'},
    ]
    ahead = [
        {'s': estado_ratio(cpl_r), 't': 'Costo por lead del sitio (etapa 1)',
         'd': '{}: {} contra {} de formulario'.format(cur['label'], money(cur['web']['inv'] / cur['web']['leads'] if cur['web']['leads'] else None),
                                                     money(cur['form']['inv'] / cur['form']['leads'] if cur['form']['leads'] else None)),
         'v': fx(cpl_r), 'o': 'objetivo: hasta 1,3×'},
        {'s': 'nd', 't': 'GA4 muestra los leads de Meta por campaña (etapa 1)',
         'd': 'Hoy GA4 ve {} de {} leads de pauta del Excel. Depende de Smart'.format(num(cur['web']['ga4leads']), num(cur['web']['leads'])),
         'v': '—', 'o': 'objetivo: sí'},
        {'s': 'nd', 't': 'Leads de calidad del sitio contra formulario (etapas 2 y 3)',
         'd': 'Proporción de leads que continúan la conversación. Se mide cuando Smart mande la calificación de cada lead',
         'v': '—', 'o': 'objetivo: igual o mayor que formulario'},
        {'s': 'info', 't': 'Conversión de lead a venta del sitio (meta final, etapa 4)',
         'd': '{}: {} ventas de {} leads del sitio. Formulario: {}. Solo cuenta las ventas informadas, y las de ese mes todavía pueden cerrarse'.format(
             prev['label'], num(prev['web']['ventas']), num(prev['web']['leads']), pct(conv_f, 1) if conv_f is not None else '—'),
         'v': pct(conv_w, 1) if conv_w is not None else '—', 'o': 'meta: 4 a 5%'},
        {'s': 'info', 't': 'Costo por venta del sitio (referencia)',
         'd': '{}: {} contra {}. Ventas del sitio: {}'.format(prev['label'], money(prev['web']['inv'] / prev['web']['ventas'] if prev['web']['ventas'] else None),
                                                              money(prev['form']['inv'] / prev['form']['ventas'] if prev['form']['ventas'] else None), num(prev['web']['ventas'])),
         'v': fx(cpv_r), 'o': 'referencia'},
        {'s': 'info', 't': 'Leads del sitio contra formulario', 'd': 'Se espera que baje al pasar inversión al sitio: no frena el avance',
         'v': pct(cur['web']['leads'] / cur['form']['leads'] * 100, 0) if cur['form']['leads'] else '—', 'o': cur['label']},
    ]
    def share(v):
        t = v['web']['inv'] + v['form']['inv']
        return v['web']['inv'] / t * 100 if t else None
    # Evolución mes a mes (Resumen de Lu; Remarketing y Tráfico al sitio solo en los dos últimos meses)
    evo = []
    for k in range(3, -1, -1):
        mi = (m - 1 - k) % 12
        b = blocks.get(mi) or {}
        fi = b.get('meta formulario') or {}
        if not fi.get('inv'):
            continue
        if k <= 1:  # mes en curso y último cerrado: los mismos números que el resto del bloque
            w = (cur if k == 0 else prev)['web']
            winv, wl, wv = w['inv'], w['leads'], w['ventas']
        else:
            filas = [b.get(n) or {} for n in ('google ads', 'meta oportunidades', 'meta remarketing', 'meta tráfico al sitio')]
            winv = sum(f.get('inv') or 0 for f in filas)
            wl = sum(f.get('leads') or 0 for f in filas)
            wv = sum(f.get('ventas') or 0 for f in filas)
        evo.append({'mes': MESES[mi][:3].capitalize() + ('*' if k == 0 else ''),
                    'fcpl': fi['inv'] / fi['leads'] if fi.get('leads') else None,
                    'wcpl': winv / wl if wl else None,
                    'fcpv': (fi['inv'] / fi['ventas']) if fi.get('ventas') and k > 0 else None,
                    'wcpv': (winv / wv) if wv and k > 0 else None})
    TS_V.clear()
    TS_V.update(V)
    datos = {'V': V, 'gate': gate, 'ahead': ahead, 'etapas': ETAPAS, 'ahora': ETAPA_ACTUAL,
             'share': [share(cur), share(prev)], 'evo': evo,
             'curLabel': cur['label'], 'prevLabel': prev['label'], 'post': leer_post_lead()}
    js = json.dumps(datos, ensure_ascii=False).replace('</', '<\\/')
    sitio_extra = _ts_sitio_extra(mes_cur, mes_prev)
    pauta = TS_CSS + TS_INDICE_HTML + '<script>window.TS=' + js + ';</script>'
    traspaso = TS_PAUTA_HTML.replace('<!--UPDATED-->', esc(updated_at)).replace('<!--OPO_ANUNCIOS-->', render_opo_anuncios(now))
    # 14/12: la tarea diaria lee hasta 20.000 filas por pestaña (Tomás sacó su tope de 3.000). Si una llega
    # a ese máximo, faltan filas (las más chicas) y los totales quedan por debajo: se avisa en la página.
    cortadas = [n for n, f in (('GA4 Eventos', 'ga4_eventos.json'), ('GA4 Llegadas', 'ga4_llegadas.json'),
                               ('GA4 Navegación', 'ga4_navegacion.json'), ('GA4 Llegadas y acciones', 'ga4_llegadas_acciones.json'))
                if len(load_optional(f, [])) - 1 >= 19999]
    if len(nav_tandas[-1]) < 19999 and 'GA4 Navegación' in cortadas:
        cortadas.remove('GA4 Navegación')
    aviso = ''
    if cortadas:
        aviso = ('<p class="note warn-note"><b>Datos de GA4 incompletos:</b> {} llegaron al máximo de 20.000 filas que lee el tablero. '
                 'Faltan las filas más chicas, así que algunos totales (leads por canal, WhatsApp, puertas de entrada) quedan por debajo '
                 'del real.</p>').format(', '.join('"{}"'.format(c) for c in cortadas))
        if 'GA4 Eventos' in cortadas:
            traspaso = traspaso.replace('<!--AVISO-->', aviso)
    sitio = traspaso + TS_SITIO_HTML.replace('<!--AVISO-->', aviso).replace('<!--SITIO_EXTRA-->', sitio_extra).replace('<!--UPDATED-->', esc(updated_at)) + TS_JS.replace('/*MODO*/', TS_MODO_JS)
    return pauta, sitio


def _ts_tabla_html(rows, cols, top=15, orden=None, filtro=None, claves=None):
    rows = [r for r in rows if not filtro or filtro(r)]
    if claves:  # parámetros registrados el 14/12: antes llegan como "(not set)"
        rows = [r for r in rows if any(str(_ts_col(r, k)).strip().lower() not in NO_SET for k in claves)]
    if orden:
        rows.sort(key=lambda r: -(parse_num(_ts_col(r, orden)) or 0))
    rows = rows[:top]
    if not rows:
        return ''
    th = ''.join('<th>{}</th>'.format(esc(c[0])) for c in cols)
    tr = ''.join('<tr>' + ''.join('<td>{}</td>'.format(esc(_ts_col(r, *c[1]))) for c in cols) + '</tr>' for r in rows)
    return '<div class="dash-table-wrap"><table class="pulso-table"><thead><tr>{}</tr></thead><tbody>{}</tbody></table></div>'.format(th, tr)


def _ts_nombre_ficha(ruta):
    """/chery/tiggo-4-1-5-l-hev -> Chery Tiggo 4 1.5 L HEV"""
    marca, modelo = ruta.strip('/').split('/')[:2]
    modelo = re.sub(r'-1$', '', modelo).replace('-', ' ')
    modelo = re.sub(r'\b(my|am) ?2\d\b', '', modelo)  # año de modelo
    modelo = re.sub(r'\b([1-3]) (\d)\b(?! asientos)', r'\1.\2', modelo)
    siglas = ('hev', 'phev', 'mhev', 'cvt', 'adas', 'dct', 'edct', 'tdi', 'tsi', 'msi', 'csh', 'dht', 'xli', 'xei', 'seg', 'srx', 'xtr',
              'sel', 'byd', 'gwm', 'gac', 'ram', 'bmw', 'jmc', 'ltz', 'xls', 'xlt', 'exl', 'wrv', 'hrv', 'suv', 'reev', 'euv', 'ice')
    def w(x):
        return x.upper() if (len(x) <= 2 and x not in ('my',)) or x in siglas else (x if x[:1].isdigit() else x.capitalize())
    return ' '.join(w(x) for x in (marca.replace('-', ' ') + ' ' + modelo).split())


def _ts_autos_html(mes_cur, mes_prev, minimo=100, visibles=15):
    """16/12 (pedido de Agos): por ficha, personas que la vieron (GA4 Páginas) contra personas que tocaron WhatsApp
    (brum_unidad_whatsapp en GA4 Recomendador). Va por personas y no por clics: una persona puede tocar varias veces."""
    pags = _ts_tabla(load_optional('ga4_paginas.json', []))
    recs = _ts_tabla(load_optional('ga4_recomendador.json', []))
    def filas(mes):
        cons = {}
        for r in recs:
            if _ts_mes(r) == mes and str(_ts_col(r, 'evento')).strip() == 'brum_unidad_whatsapp':
                k = str(_ts_col(r, 'pagina')).strip()
                cons[k] = cons.get(k, 0) + (parse_num(_ts_col(r, 'usuarios')) or 0)
        res = []
        for r in pags:
            k = str(_ts_col(r, 'pagina')).strip()
            if _ts_mes(r) != mes or k.strip('/').count('/') != 1 or k.startswith(('/marcas/', '/herramientas', '/notas', '/panel', '/videos')):
                continue
            vieron = parse_num(_ts_col(r, 'usuarios')) or 0
            if vieron >= minimo:
                c = cons.get(k, 0)
                res.append((_ts_nombre_ficha(k), vieron, c, c / vieron * 100))
        return sorted(res, key=lambda x: (-x[3], -x[1])) if cons else []
    mes, fs = mes_cur, filas(mes_cur)
    if len(fs) < 10:  # primeros días del mes: todavía no hay volumen, se muestra el mes cerrado
        ant = filas(mes_prev)
        if len(ant) > len(fs):
            mes, fs = mes_prev, ant
    if not fs:
        return '', ''
    tope = fs[0][3] or 1
    def tabla(xs):
        tr = ''.join(
            '<tr><td class="wrap">{}</td><td class="num">{}</td><td class="num">{}</td><td style="min-width:150px">'
            '<span style="display:flex;align-items:center;gap:8px"><b style="min-width:3.4em;text-align:right">{}</b>'
            '<i style="display:block;flex:1;height:8px"><i style="display:block;height:8px;border-radius:4px;background:var(--ts-web);width:{:.0f}%"></i></i></span></td></tr>'
            .format(esc(n), num(v), num(c), pct(p), p / tope * 100) for n, v, c, p in xs)
        return ('<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Auto</th><th class="num">Lo vieron</th>'
                '<th class="num">Consultaron</th><th>% que consultó</th></tr></thead><tbody>' + tr + '</tbody></table></div>')
    mas = max(fs, key=lambda x: x[2])
    vistos = sorted(fs, key=lambda x: -x[1])[:10]
    poco = min(vistos, key=lambda x: x[3])
    out = ('<p class="ts-do"><b>Más consultado:</b> {} ({} personas). <b>Mejor porcentaje:</b> {} ({}). '
           '<b>Muy visto y poco consultado:</b> {} ({} personas lo vieron, consultó el {}).</p>').format(
               esc(mas[0]), num(mas[2]), esc(fs[0][0]), pct(fs[0][3]), esc(poco[0]), num(poco[1]), pct(poco[3]))
    out += tabla(fs[:visibles])
    if len(fs) > visibles:
        out += '<details><summary>Ver los otros {} autos</summary>{}</details>'.format(len(fs) - visibles, tabla(fs[visibles:]))
    out += ('<div class="note"><b>Cómo leer esta tabla</b><ul style="margin:6px 0 0;padding-left:18px">'
            '<li>Cada fila es una versión. Solo aparecen los autos que vieron al menos {} personas: con menos, una sola consulta mueve mucho el porcentaje.</li>'
            '<li>"Consultaron" son las personas que tocaron el botón de WhatsApp en la ficha. No es un lead confirmado.</li>'
            '<li>Varios autos tienen menos de 10 consultas: las diferencias chicas entre ellos no dicen mucho.</li>'
            '<li>Un porcentaje bajo es una señal para revisar precio, fotos y datos de esa ficha.</li></ul>'
            'Fuente: GA4. Personas, aproximado.</div>').format(minimo)
    return out, '{} {}'.format(MESES[int(mes[4:6]) - 1].capitalize(), mes[:4])


def _ts_reco_html(mes_cur, mes_prev, minimo=30):
    """16/12 (pedido de Agos): recorrido del recomendador en personas. Turno, decidido y motivo no se muestran:
    llegan casi vacíos desde el 14/12 y no alcanzan para saber en qué respuesta se corta la charla."""
    pags = _ts_tabla(load_optional('ga4_paginas.json', []))
    recs = _ts_tabla(load_optional('ga4_recomendador.json', []))
    def pasos(mes):
        entro = sum(parse_num(_ts_col(r, 'usuarios')) or 0 for r in pags
                    if _ts_mes(r) == mes and str(_ts_col(r, 'pagina')).strip() == '/recomendador')
        def personas(evento):
            # Una persona aparece en una fila por cada turno: de las filas con turno se toma la mayor, no la suma
            g = {}
            for r in recs:
                if _ts_mes(r) != mes or str(_ts_col(r, 'evento')).strip() != evento or str(_ts_col(r, 'pagina')).strip() != '/recomendador':
                    continue
                k = (str(_ts_col(r, 'turno')).strip().lower() in NO_SET, str(_ts_col(r, 'decidido')).strip(), str(_ts_col(r, 'motivo')).strip())
                g[k] = max(g.get(k, 0), parse_num(_ts_col(r, 'usuarios')) or 0)
            return sum(g.values())
        return [entro, personas('brum_chat_inicio'), personas('brum_chat_turno'), personas('brum_chat_whatsapp')]
    def nombre(mes):
        return MESES[int(mes[4:6]) - 1].capitalize()
    cur, ant, mes, mes_a = pasos(mes_cur), pasos(mes_prev), mes_cur, mes_prev
    if cur[0] < minimo:
        cur, ant, mes = ant, None, mes_prev
    if cur[0] < minimo or not cur[1]:
        return ''
    if ant and (ant[0] < minimo or not ant[1]):
        ant = None
    nombres = ['Entraron al recomendador', 'Empezaron la charla', 'Siguieron la charla (al menos una respuesta)', 'Pasaron a WhatsApp']
    tr = ''
    sigue = [round(x / cur[0] * 100) for x in cur]
    for k, n in enumerate(nombres):
        p = cur[k] / cur[0] * 100
        tr += ('<tr><td style="white-space:normal">{}</td><td class="num">{}</td><td style="min-width:150px"><span style="display:flex;align-items:center;gap:8px">'
               '<b style="min-width:2.6em;text-align:right">{}</b><i style="display:block;flex:1;height:8px">'
               '<i style="display:block;height:8px;border-radius:4px;background:var(--ts-web);width:{:.0f}%"></i></i></span></td>'
               '<td class="num" style="color:var(--s-bad)">{}</td>{}</tr>').format(
                   n, num(cur[k]), sigue[k], min(p, 100), '' if k == 0 else num(max(0, sigue[k - 1] - sigue[k])),
                   '<td class="num">{}</td>'.format(num(ant[k] / ant[0] * 100)) if ant else '')
    tabla = ('<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Paso</th><th class="num">Personas</th><th>Siguen, de cada 100</th>'
             '<th class="num">Se fueron antes de este paso</th>{}</tr></thead><tbody>{}</tbody></table></div>').format(
                 '<th class="num">Seguían en {}</th>'.format(nombre(mes_a).lower()) if ant else '', tr)
    cortos = ['entraron', 'empezaron la charla', 'siguieron la charla', 'pasaron a WhatsApp']
    tasas = [(cur[k] / cur[k - 1], k) for k in (1, 2, 3) if cur[k - 1]]
    k = min(tasas)[1]
    res = '<p class="ts-do"><b>Dónde se pierde más gente en {}:</b> de {} personas que {}, {} {}.'.format(
        nombre(mes).lower(), num(cur[k - 1]), cortos[k - 1], num(cur[k]), cortos[k])
    if ant and cur[2] and ant[2] and ant[3] and cur[3] / cur[2] < ant[3] / ant[2] / 2:
        res += (' En {} pasaban a WhatsApp {} de cada 100 que seguían la charla y ahora {}: antes de sacar conclusiones, confirmar con Smart '
                'si es una caída real o un cambio en la medición.').format(nombre(mes_a).lower(), num(ant[3] / ant[2] * 100), num(cur[3] / cur[2] * 100))
    res += '</p>'
    # 16/12 (pedido de Agos): la lectura en una frase, siempre con los números del día
    va = [max(0, sigue[k - 1] - sigue[k]) for k in (1, 2, 3)]
    def vb(n, uno, varios):
        return '{} {}'.format(num(n), uno if n == 1 else varios)
    lectura = ('<p class="ts-do"><b>Cómo se lee:</b> de cada 100 personas que entran al recomendador, {}, {}, {} y {}. '
               'Que no pasen a WhatsApp no quiere decir que se hayan ido del sitio: pueden haber seguido mirando autos, y con estos datos no lo podemos ver.</p>').format(
                   vb(va[0], 'no empieza la charla', 'no empiezan la charla'), vb(va[1], 'la empieza pero no la sigue', 'la empiezan pero no la siguen'),
                   vb(va[2], 'charla y no pasa a WhatsApp', 'charlan y no pasan a WhatsApp'), vb(sigue[3], 'pasa', 'pasan'))
    return res + tabla + lectura + ('<p class="note">El 100 de la primera fila es el punto de partida: todas las personas que entraron. Cuenta personas (aproximado) en la página /recomendador. Todavía no se puede ver en qué respuesta abandonan ni por qué: '
                          'esos datos se registran desde el 14/12 y llegan casi vacíos. Fuente: GA4.</p>')


# Marcas y modelos que la gente busca y que no están en el sitio. Primero se mira siempre el catálogo: si un día se suman, salen solos de acá.
BUSQ_FUERA = {'jac': 'JAC', 'soueast': 'Soueast', 'iveco': 'Iveco Daily', 'daily': 'Iveco Daily', 'sprinter': 'Mercedes-Benz Sprinter'}
BUSQ_DISCONTINUADOS = {'etios': 'Toyota Etios', 'focus': 'Ford Focus', 'fiesta': 'Ford Fiesta', 'ecosport': 'Ford EcoSport',
                       'golf trend': 'VW Gol Trend', 'gol trend': 'VW Gol Trend', 'suran': 'VW Suran', 'voyage': 'VW Voyage', 'bora': 'VW Bora',
                       'palio': 'Fiat Palio', 'siena': 'Fiat Siena', 'punto': 'Fiat Punto', 'corsa': 'Chevrolet Corsa', 'aveo': 'Chevrolet Aveo',
                       'agile': 'Chevrolet Agile', 'clio': 'Renault Clio', 'fluence': 'Renault Fluence', '206': 'Peugeot 206', '207': 'Peugeot 207'}
BUSQ_ALIAS = {'vw': 'volkswagen', 'mercedes': 'mercedes benz', 'chevy': 'chevrolet', 'cherry': 'chery',
              'hiunday': 'hyundai', 'hyunday': 'hyundai', 'hiundai': 'hyundai'}


def _ts_busq_norm(t):
    t = str(t or '').strip().lower()
    for a, b in (('á', 'a'), ('é', 'e'), ('ë', 'e'), ('í', 'i'), ('ó', 'o'), ('ú', 'u'), ('ü', 'u')):
        t = t.replace(a, b)
    return ' '.join(re.sub(r'[^a-z0-9ñ ]+', ' ', t).split())


def _ts_busquedas_html(busq, visibles=10):
    """16/12 (pedido de Agos): agrupa las búsquedas sin resultados por el auto que se quería encontrar y separa
    "lo tenemos y el buscador no lo encuentra" de "no lo tenemos"."""
    import difflib
    # Catálogo: lo que aparece en GA4 (fichas vistas y evento de ver auto), de todos los meses
    marcas, modelos = {}, {}
    for r in _ts_tabla(load_optional('ga4_autos.json', [])):
        ma, mo = str(_ts_col(r, 'marca')).strip(), str(_ts_col(r, 'modelo')).strip()
        if ma.lower() in NO_SET or mo.lower() in NO_SET:
            continue
        marcas[_ts_busq_norm(ma)] = ma
        if len(_ts_busq_norm(mo)) >= 2:
            modelos.setdefault(_ts_busq_norm(mo), ma + ' ' + mo)
    for f in ('ga4_paginas.json', 'ga4_recomendador.json', 'ga4_llegadas.json'):
        for r in _ts_tabla(load_optional(f, [])):
            m = re.match(r'^/([a-z0-9-]+)/([a-z0-9-]+)', str(_ts_col(r, 'pagina')).strip())
            if not m or m[1] in ('marcas', 'herramientas', 'notas', 'panel', 'videos', 'buscar', 'recomendador'):
                continue
            ma = marcas.setdefault(m[1].replace('-', ' '), m[1].replace('-', ' ').title())
            w = m[2].split('-')[0]
            if len(w) >= 4 and w not in ('nuevo', 'nueva', 'great') and not any(k.split()[0] == w for k in modelos):
                modelos[w] = ma + ' ' + w.capitalize()

    def parecido(t, opciones):
        if t in opciones:
            return t
        if len(t) < 5 or (opciones is marcas and len(t) < 6):
            return None
        c = difflib.get_close_matches(t, [o for o in opciones if len(o) >= 5], 1, 0.75)
        return c[0] if c else None

    def clasificar(t):
        """(grupo, nombre): 'tenemos' | 'no' | 'disc' | None"""
        pal = t.split()
        marca, resto = None, pal
        for n in (2, 1):
            if marca is None and len(pal) >= n:
                q = ' '.join(pal[:n])
                k = parecido(BUSQ_ALIAS.get(q, q), marcas)
                if k and not (n == 2 and parecido(BUSQ_ALIAS.get(pal[0], pal[0]), marcas)):
                    marca, resto = k, pal[n:]
        if resto and resto[0] == 'benz':
            resto = resto[1:]
        rt = ' '.join(resto)
        if marca and not rt:
            return ('filtro' if t == marca else 'tenemos'), marcas[marca]
        propios = {k: v for k, v in modelos.items() if not marca or v.startswith(marcas[marca])}
        partes = {' '.join(resto[a:b]) for a in range(len(resto)) for b in range(a + 1, len(resto) + 1)}
        partes = [q for q in partes if q in propios and not (len(q) < 3 and not marca)]
        if partes:  # la parte más larga que sea un modelo del catálogo
            q = max(partes, key=len)
            exacto = q == rt and (not marca or t.startswith(marca + ' '))
            return ('filtro' if exacto else 'tenemos'), propios[q]
        for dic, g in ((BUSQ_DISCONTINUADOS, 'disc'), (BUSQ_FUERA, 'no')):
            for k, v in dic.items():
                if re.search(r'(^| )' + k + r'( |$)', t) or t.startswith(k):
                    return g, v
        k = parecido(rt, propios)
        if k:
            return 'tenemos', propios[k]
        return None, t

    con, sin, crudo = set(), {}, {}
    for r in busq:
        crudo_t = str(_ts_col(r, 'texto')).strip()
        t = _ts_busq_norm(crudo_t)
        if crudo_t.lower() in NO_SET or not t:
            continue
        if str(_ts_col(r, 'resultados')).strip() == '0':
            sin[t] = sin.get(t, 0) + (parse_num(_ts_col(r, 'usuarios')) or 0)
            crudo.setdefault(t, crudo_t)
        else:
            con.add(t)
    if not sin:
        return ''
    filtrados = [t for t in sin if t in con]  # a otras personas el mismo texto sí les dio autos: suele ser por filtros
    grupos, dudosos = {}, []
    catalogo = list(marcas) + list(modelos)
    for t, n in sin.items():
        if t in con:
            continue
        # a medio escribir: es el comienzo de otra búsqueda o de un nombre del catálogo
        if (len(t) < 3 and t not in BUSQ_ALIAS) or any(o != t and o.startswith(t) for o in list(sin) + list(con) + catalogo):
            if t not in BUSQ_ALIAS and t not in catalogo:
                continue
        g, nombre = clasificar(t)
        if g:
            grupos.setdefault(g, {}).setdefault(nombre, []).append((n, crudo[t]))
        elif len(t) >= 4 and re.search('[aeiou]', t):
            dudosos.append(crudo[t])

    def tabla(g):
        fs = sorted(((sum(n for n, _ in v), k, [x for _, x in sorted(v, key=lambda z: -z[0])]) for k, v in grupos.get(g, {}).items()), key=lambda x: (-x[0], x[1]))
        def t(xs):
            return ('<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Auto o marca</th><th>Lo escribieron así</th><th class="num">Personas</th></tr></thead><tbody>'
                    + ''.join('<tr><td class="wrap">{}</td><td class="wrap">{}</td><td class="num">{}</td></tr>'.format(
                        esc(k), esc(', '.join(v[:4])), num(n)) for n, k, v in xs) + '</tbody></table></div>')
        if not fs:
            return '<p class="note">Ninguno por ahora.</p>'
        if len(fs) <= visibles + 3:  # no esconder una o dos filas
            return t(fs)
        return t(fs[:visibles]) + ('<details><summary>Ver los otros {}</summary>{}</details>'.format(len(fs) - visibles, t(fs[visibles:])) if len(fs) > visibles else '')

    out = ('<h3 class="sub">Lo tenemos, pero el buscador no lo encuentra</h3>'
           '<p class="section-note">Para corregir en el buscador: que reconozca siglas, errores de tipeo y otras formas de escribir el nombre.</p>' + tabla('tenemos')
           + '<h3 class="sub">No lo tenemos</h3><p class="section-note">No vimos fichas de estos autos en GA4. Confirmar con BRUM si conviene sumarlos.</p>' + tabla('no'))
    if grupos.get('disc'):
        out += ('<h3 class="sub">Modelos que ya no se venden 0km</h3><p class="section-note">Se puede mostrar una alternativa 0km en lugar de una página vacía.</p>' + tabla('disc'))
    if grupos.get('filtro'):
        bien = sorted(grupos['filtro'], key=str.lower)
        out += ('<details><summary>Bien escritos y sin resultados ({})</summary><p class="note">Los tenemos y el nombre está bien escrito: '
                'lo más probable es que la persona tuviera filtros puestos. {}.</p></details>').format(len(bien), esc(', '.join(bien)))
    if dudosos:
        out += '<details><summary>Sin clasificar ({})</summary><p class="note">{}</p></details>'.format(len(dudosos), esc(', '.join(sorted(dudosos, key=str.lower)[:40])))
    out += ('<div class="note"><b>Cómo leer esta tabla</b><ul style="margin:6px 0 0;padding-left:18px">'
            '<li>"Personas" es aproximado: quien probó dos formas de escribirlo cuenta dos veces.</li>'
            '<li>Son pocos casos: el texto que busca la gente se registra desde el 14/12.</li>'
            '<li>No se incluyen textos a medio escribir{}.</li>'
            '</ul>Fuente: GA4.</div>').format(
                ' ni {} textos que a otras personas sí les mostraron autos'.format(len(filtrados)) if filtrados else '')
    return out


def _ts_nombre_pagina(p):
    fijos = {'/': 'Home', '/buscar': 'Buscador', '/recomendador': 'Recomendador IA', '/notas': 'Notas', '/videos': 'Videos', '/herramientas': 'Herramientas',
             '/herramientas/patentamiento': 'Calculadora de patentamiento', '/herramientas/patente-anual': 'Calculadora de patente anual',
             '/herramientas/prestamo-prendario': 'Calculadora de préstamo prendario', '/herramientas/seguro': 'Calculadora de seguro',
             '/herramientas/combustible': 'Calculadora de combustible', '/herramientas/puntos-de-carga': 'Mapa de puntos de carga'}
    if p in fijos:
        return fijos[p]
    partes = p.strip('/').split('/')
    ult = partes[-1].replace('-', ' ')
    if partes[0] == 'marcas' and len(partes) == 2:
        return 'Marca: ' + (ult.upper() if len(ult) <= 3 else ult.title())
    if partes[0] == 'notas':
        return 'Nota: ' + ult.capitalize()
    if partes[0] == 'herramientas':
        return 'Herramienta: ' + ult.capitalize()
    return 'Ficha: ' + _ts_nombre_ficha(p) if len(partes) == 2 else p


def _ts_llegadas_html(lleg, minimo=50, visibles=15):
    """16/12 (pedido de Agos): una fila por página (antes se repetía por canal), con cuántas visitas se quedan y de dónde vienen."""
    origen = {'google': 'Google pago', 'meta': 'Facebook e Instagram (pauta)', 'an': 'Audience Network (pauta)', 'org': 'Google y otros buscadores, sin pauta',
              'dir': 'Directo', 'redes': 'Redes, sin pauta', 'ia': 'ChatGPT y otras IA', 'sin': 'Sin identificar', 'otros': 'Otros'}
    reservadas = ('marcas', 'herramientas', 'notas', 'panel', 'videos', 'buscar', 'recomendador')
    pags, sin_id, an, resto = {}, 0, [0, 0], [0, 0]
    for r in lleg:
        p = str(_ts_col(r, 'pagina')).strip().split('?')[0]
        v, q = parse_num(_ts_col(r, 'sesiones')) or 0, parse_num(_ts_col(r, 'sesiones con')) or 0
        if p.startswith('/panel'):  # uso interno
            continue
        if p.lower() == '(not set)':
            sin_id += v
            continue
        p = '/' + p.strip('/')
        g = _ts_grupo(_ts_col(r, 'fuente'), _ts_col(r, 'canal'))
        x = pags.setdefault(p, [0, 0, {}])
        x[0] += v
        x[1] += q
        x[2][g] = x[2].get(g, 0) + v
        if p.count('/') == 2 and p.split('/')[1] not in reservadas:
            t = an if g == 'an' else resto
            t[0] += v
            t[1] += q
    fs = sorted(([_ts_nombre_pagina(p), v, q / v * 100] + list(max(o.items(), key=lambda z: z[1])) for p, (v, q, o) in pags.items() if v >= minimo),
                key=lambda x: -x[1])
    if not fs:
        return ''
    def tabla(xs):
        tr = ''
        for n, v, pq, g, gv in xs:
            col = 'var(--s-bad)' if pq < 45 else 'var(--s-warn)' if pq < 60 else 'var(--s-ok)'
            tr += ('<tr><td class="wrap">{}</td><td class="num">{}</td><td style="min-width:150px"><span style="display:flex;align-items:center;gap:8px">'
                   '<b style="min-width:2.8em;text-align:right">{}</b><i style="display:block;flex:1;height:8px"><i style="display:block;height:8px;border-radius:4px;'
                   'background:{};width:{:.0f}%"></i></i></span></td><td style="white-space:normal">{} <span style="color:var(--color-fg-muted)">({})</span></td></tr>').format(
                       esc(n), num(v), pct(pq, 0), col, pq, esc(origen.get(g, 'Otros')), pct(gv / v * 100, 0))
        return ('<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Entran por</th><th class="num">Visitas</th><th>Se quedan</th>'
                '<th>Vienen sobre todo de</th></tr></thead><tbody>' + tr + '</tbody></table></div>')
    peor = min(fs[:10], key=lambda x: x[2])
    out = '<p class="ts-do"><b>Por donde más entran:</b> {} ({} visitas, se queda el {}). <b>Donde más gente se va:</b> {} ({} visitas, se queda el {}).'.format(
        esc(fs[0][0]), num(fs[0][1]), pct(fs[0][2], 0), esc(peor[0]), num(peor[1]), pct(peor[2], 0))
    if an[0] >= 100 and resto[0] >= 100:
        out += ' En las fichas de autos, las visitas de Audience Network se quedan el {} y las del resto, el {}.'.format(pct(an[1] / an[0] * 100, 0), pct(resto[1] / resto[0] * 100, 0))
        if _ts_mes(lleg[0]) == '202612':
            out += ' Audience Network se sacó de casi todas las campañas el 15/12: estos datos son casi todos de antes.'
    out += '</p>'
    if len(fs) <= visibles + 3:
        out += tabla(fs)
    else:
        out += tabla(fs[:visibles]) + '<details><summary>Ver las otras {} páginas</summary>{}</details>'.format(len(fs) - visibles, tabla(fs[visibles:]))
    out += ('<div class="note"><b>Cómo leer esta tabla</b><ul style="margin:6px 0 0;padding-left:18px">'
            '<li>"Se quedan" son las visitas que interactuaron: estuvieron más de 10 segundos, vieron otra página o hicieron una acción importante. Verde: 60% o más. Amarillo: de 45% a 60%. Rojo: menos de 45%.</li>'
            '<li>"Vienen sobre todo de" es el origen con más visitas, y entre paréntesis, qué parte del total trae. Si una ficha está en rojo, mirar primero de dónde viene la gente y después la ficha.</li>'
            '<li>Solo páginas con al menos {} visitas.{}</li></ul>Fuente: GA4.</div>').format(
                minimo, ' Quedan afuera {} visitas en las que GA4 no registró la página.'.format(num(sin_id)) if sin_id else '')
    return out


def _ts_sitio_extra(mes_cur, mes_prev):
    """Bloques que se activan solos cuando Tomás carga las pestañas pedidas el 11/12."""
    def bloque(titulo, que, cuerpo, pedido):
        if cuerpo:
            return '<section class="ts-sec"><h2>{}</h2><p class="section-note">{}</p>{}</section>'.format(titulo, que, cuerpo)
        return ('<section class="ts-sec"><h2>{}</h2><div class="ts-pend"><b>Pendiente de datos.</b> {} '
                '<span>Se completa con la pestaña "{}" de la planilla de Tomás. Los datos de búsquedas, autos y charla se registran desde el 14/12.</span></div></section>').format(titulo, que, pedido)
    def del_mes(nombre):
        t = _ts_tabla(load_optional(nombre, []))
        cur = [r for r in t if _ts_mes(r) == mes_cur]
        return cur or [r for r in t if _ts_mes(r) == mes_prev]
    busq = del_mes('ga4_busquedas.json')
    lleg = del_mes('ga4_llegadas.json')
    out = ''
    out += bloque('Qué buscó la gente y no encontró',
                  'Autos que la gente escribió en el buscador del sitio y no le apareció ninguno.',
                  _ts_busquedas_html(busq), 'GA4 Búsquedas')
    autos_html, autos_mes = _ts_autos_html(mes_cur, mes_prev)
    out += bloque('Autos más vistos contra más consultados',
                  'De cada 100 personas que vieron la ficha de un auto, cuántas tocaron el botón de WhatsApp para consultar. '
                  'Ordenado de mayor a menor porcentaje' + (' · ' + autos_mes if autos_mes else '') + '.',
                  autos_html, 'GA4 Páginas')
    out += bloque('Recomendador IA: hasta dónde llega la gente',
                  'De cada 100 personas que entran al recomendador, cuántas siguen en cada paso y cuántas se van en el camino.',
                  _ts_reco_html(mes_cur, mes_prev), 'GA4 Recomendador')
    out += bloque('Por dónde entra la gente',
                  'La primera página que ve cada visita y cuántas se quedan. Una página con muchas visitas y pocas que se quedan está perdiendo gente apenas entra.',
                  _ts_llegadas_html(lleg), 'GA4 Llegadas')
    return out


TS_CSS = r"""<style>
:root{--s-ok:#12a150;--s-warn:#f5b800;--s-bad:#e5203a;--s-info:#0a6cff;--s-nd:#111;--ts-web:#1f6f8b;--ts-form:#b8731f}
@media (prefers-color-scheme: dark){:root:not([data-theme="light"]){--s-nd:#ece9e2;--ts-web:#5fb3d1;--ts-form:#e0a24f}}
:root[data-theme="dark"]{--s-nd:#ece9e2;--ts-web:#5fb3d1;--ts-form:#e0a24f}
.ts-wrap{margin:8px 0 40px}
.ts-sec{margin-bottom:36px}
.ts-top{display:flex;justify-content:space-between;align-items:center;gap:12px;flex-wrap:wrap;margin:10px 0 16px}
.ts-seg{display:inline-flex;border:1px solid var(--color-border-line);border-radius:999px;padding:3px;background:var(--color-panel)}
.ts-seg button{font:inherit;font-size:.9em;border:0;background:transparent;color:var(--color-fg-muted);padding:7px 14px;border-radius:999px;cursor:pointer;min-height:36px}
.ts-seg button[aria-pressed="true"]{background:var(--color-fg);color:var(--color-bg)}
.ts-legend{display:flex;gap:14px;flex-wrap:wrap;font-size:.8em;color:var(--color-fg-muted)}
.ts-legend span,.ts-key span{display:flex;align-items:center;gap:6px}
.ts-sw{width:11px;height:11px;border-radius:3px;display:inline-block}
.ts-g3{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:14px}
.ts-g2{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:16px}
@media(max-width:760px){.ts-g3,.ts-g2{grid-template-columns:minmax(0,1fr)}}
.ts-vs{border:1px solid var(--color-border-line);border-radius:10px;padding:16px 18px;background:var(--color-bg)}
.ts-vs.dark{background:var(--color-fg);color:var(--color-bg);border-color:var(--color-fg)}
.ts-vs .lab{font-size:.82em;opacity:.75}
.ts-vs .nums{font-family:var(--font-serif);font-size:1.75em;line-height:1.15;margin:6px 0 4px;display:flex;gap:8px;align-items:baseline;flex-wrap:wrap}
.ts-vs .nums small{font-family:var(--font-sans);font-size:.5em;opacity:.6}
.ts-vs .w{color:var(--ts-web)}.ts-vs .f{color:var(--ts-form)}
.ts-vs.dark .w{color:color-mix(in srgb,var(--ts-web) 55%,var(--color-bg))}.ts-vs.dark .f{color:color-mix(in srgb,var(--ts-form) 55%,var(--color-bg))}
.ts-vs .say{font-size:.85em;opacity:.85}
.ts-panel{background:var(--color-panel);border:1px solid var(--color-border-line);border-radius:10px;padding:18px}
.ts-stepper{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:8px}
@media(max-width:760px){.ts-stepper{grid-template-columns:minmax(0,1fr)}}
.ts-st{border:1px solid var(--color-border-line);border-radius:10px;padding:12px;background:var(--color-bg);position:relative}
.ts-st .n{font-family:var(--font-serif);font-size:1.4em;line-height:1}
.ts-st .nm{font-weight:600;font-size:.9em;margin:4px 0 6px}
.ts-st .gate{font-size:.78em;color:var(--color-fg-muted);line-height:1.4}
.ts-st.now{border:2px solid var(--s-info);background:color-mix(in srgb,var(--s-info) 6%,var(--color-bg))}
.ts-st.now .n{color:var(--s-info)}
.ts-st .here{position:absolute;top:10px;right:10px;font-size:.72em;font-weight:600;color:#fff;background:var(--s-info);border-radius:999px;padding:1px 8px}
.ts-st.later{opacity:.6}
.ts-gb{margin-top:16px}
.ts-gb-head{display:flex;justify-content:space-between;align-items:baseline;gap:12px;flex-wrap:wrap}
.ts-gb-head b{font-size:1em}
.ts-count{font-family:var(--font-serif);font-size:1.2em}
.ts-prog{display:flex;gap:6px;margin:10px 0 14px}.ts-prog span{flex:1;height:12px;border-radius:6px}
.ts-conds{display:grid;gap:8px}
.ts-cond{display:grid;grid-template-columns:auto minmax(0,1fr) auto;gap:12px;align-items:center;padding:10px 12px;border:1px solid var(--color-border-line);border-radius:8px;background:var(--color-bg)}
.ts-dot{width:14px;height:14px;border-radius:50%;flex:none;display:inline-block}
.ts-ok{background:var(--s-ok)}.ts-bad{background:var(--s-bad)}.ts-warn{background:var(--s-warn)}.ts-info{background:var(--s-info)}.ts-nd{background:var(--s-nd)}
.ts-cond b{font-weight:600}.ts-cond small{display:block;color:var(--color-fg-muted);font-size:.8em}
.ts-cond .val{text-align:right;white-space:nowrap}.ts-cond .val b{display:block;font-family:var(--font-serif);font-size:1.2em;font-weight:400}
.ts-key{display:flex;gap:14px;flex-wrap:wrap;font-size:.8em;color:var(--color-fg-muted);margin-top:10px}
.ts-key .ts-dot{width:11px;height:11px}
.ts-verdict{margin-top:14px;font-size:.92em;padding:10px 12px;border-left:4px solid var(--s-info);background:color-mix(in srgb,var(--s-info) 7%,transparent);border-radius:0 6px 6px 0}
.ts-fun h3{display:flex;align-items:center;gap:8px;font-family:var(--font-serif);font-weight:400;font-size:1.15em;margin:0}
.ts-fun .inv{font-size:.82em;color:var(--color-fg-muted);margin:2px 0 14px}
.ts-fs-row{display:flex;justify-content:space-between;gap:8px;font-size:.86em;margin-bottom:4px}
.ts-fs-row b{font-family:var(--font-serif);font-size:1.3em;font-weight:400;white-space:nowrap}
.ts-fbar{height:24px;border-radius:5px;margin:0 auto}
.ts-fbar.zero{height:0;border-top:2px dashed var(--color-border-line);border-radius:0}
.ts-pend-bar .ts-fbar{background:repeating-linear-gradient(45deg,var(--color-border-line) 0 6px,transparent 6px 12px)!important;border:1px dashed var(--color-fg-muted)}
.ts-pend-bar b{color:var(--color-fg-muted)}
.ts-drop{font-size:.8em;color:var(--color-fg-muted);text-align:center;margin:6px 0 10px}.ts-drop b{color:var(--color-fg)}
.ts-kpis{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin-top:14px;padding-top:12px;border-top:1px solid var(--color-border-line)}
.ts-kpis div{font-size:.8em;color:var(--color-fg-muted)}.ts-kpis div b{display:block;font-family:var(--font-serif);font-size:1.3em;font-weight:400;color:var(--color-fg)}
table.ts-side{width:100%;border-collapse:collapse;font-size:.9em;font-variant-numeric:tabular-nums}
table.ts-side th,table.ts-side td{padding:9px 10px;border-bottom:1px solid var(--color-border-line);text-align:right;white-space:nowrap}
table.ts-side th:first-child,table.ts-side td:first-child{text-align:left;white-space:normal}
table.ts-side thead th{font-size:.78em;color:var(--color-fg-muted);font-weight:600}
table.ts-side td.best{font-weight:700}
.ts-fig{position:relative;height:240px}.ts-fig svg{position:absolute;inset:0;width:100%;height:100%}
.ts-fig text{font-size:12px;fill:var(--color-fg-muted)}
.ts-crow{display:grid;grid-template-columns:minmax(0,16em) minmax(0,1fr) 5em 4.5em 3.5em 5.5em;gap:10px;align-items:center;margin-bottom:9px;font-size:.88em}
.ts-crow .num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}
.ts-crow .num b{font-family:var(--font-serif);font-size:1.1em;font-weight:400}
.ts-chead{font-size:.75em;color:var(--color-fg-muted)}
.ts-track{height:12px;background:var(--color-border-line);border-radius:6px;overflow:hidden}
.ts-bar{display:block;height:100%;background:var(--ts-web);border-radius:6px}.ts-bar.q{background:var(--color-fg-muted)}
.ts-bar.unk{background:repeating-linear-gradient(45deg,var(--color-fg-muted) 0 5px,transparent 5px 10px)}
@media(max-width:600px){.ts-crow{grid-template-columns:minmax(0,1fr) 4em 3.6em 2.6em 4.2em;row-gap:4px}.ts-crow .ts-track{grid-column:1/-1;grid-row:2}.ts-chead .ts-track{display:none}}
.ts-prow{display:grid;grid-template-columns:minmax(0,13em) minmax(0,1fr) 5em;gap:10px;align-items:center;margin-bottom:9px;font-size:.88em}
.ts-prow .num{text-align:right;font-variant-numeric:tabular-nums}
.ts-bigs{display:flex;gap:28px;flex-wrap:wrap}.ts-bigs b{display:block;font-family:var(--font-serif);font-size:2.2em;font-weight:400;line-height:1.1}
.ts-lab{font-size:.82em;color:var(--color-fg-muted)}
.ts-stack{display:flex;height:32px;border-radius:6px;overflow:hidden;margin-top:6px}
.ts-stack span{display:flex;align-items:center;justify-content:center;color:#fff;font-size:.8em;font-weight:600;white-space:nowrap}
.ts-rrow{display:grid;grid-template-columns:minmax(0,11em) minmax(0,1fr) auto;gap:10px;align-items:center;margin-bottom:9px;font-size:.88em}
.ts-rrow .num{white-space:nowrap;text-align:right;font-variant-numeric:tabular-nums}
.ts-bar.bad{background:var(--s-bad)}
.ts-flow{height:540px;margin:6px 0 4px}.ts-flow svg{display:block;overflow:visible}
.ts-flow text{paint-order:stroke;stroke:var(--color-bg);stroke-width:4px;stroke-linejoin:round;fill:var(--color-fg);font-size:13px}
.ts-flow text.v{font-weight:600}.ts-flow text.h{fill:var(--color-fg-muted);font-size:12.5px}
.ts-flow .fr{fill:var(--ts-web);opacity:.26}.ts-flow .fh{fill:var(--ts-web);opacity:.16}.ts-flow .fl{fill:var(--s-bad);opacity:.18}.ts-flow .nr{fill:var(--ts-web)}.ts-flow .nl{fill:var(--s-bad)}
.ts-flow-m{display:none}
.oa{border-top:1px solid var(--color-border-line)}.oa:first-of-type{border-top:0}
.oa summary{display:grid;grid-template-columns:1em 7em minmax(0,1fr) 5.5em 11em;gap:12px;align-items:center;padding:10px 0;cursor:pointer;font-size:.9em;list-style:none}
.oa summary::-webkit-details-marker{display:none}.oa summary::before{content:"▸";color:var(--color-fg-muted)}.oa[open] summary::before{content:"▾"}
.oa .num{text-align:right;font-variant-numeric:tabular-nums;white-space:nowrap}.oa-m{font-weight:600}.oa-s{color:var(--color-fg-muted);font-size:.92em}
.oa-sin{font-size:.88em;color:var(--s-bad)}.oa .dash-table-wrap{margin:0 0 12px}
@media(max-width:700px){.oa summary{grid-template-columns:1em minmax(0,1fr) 5.5em;row-gap:4px}.oa summary>.ts-track,.oa-sin,.oa-s{grid-column:2/-1}.oa .oa-s{text-align:left}.oa summary .oa-m{order:0}.oa summary>.num:not(.oa-s){order:1}.oa summary>.ts-track,.oa-sin{order:2}.oa-s{order:3}}
@media(max-width:700px){.ts-flow{display:none}.ts-flow-m{display:grid}}
.ts-pend{border:1px dashed var(--color-fg-muted);border-radius:10px;padding:14px 16px;font-size:.9em;color:var(--color-fg-muted)}
.ts-pend b{color:var(--color-fg)}.ts-pend span{display:block;margin-top:4px;font-size:.9em}
.ts-chips{display:flex;gap:8px;flex-wrap:wrap;margin-top:10px}.ts-chips span{border:1px dashed var(--color-fg-muted);border-radius:999px;padding:4px 12px;font-size:.82em;color:var(--color-fg-muted)}
#vista-sitio,#vista-traspaso{display:none}
body.modo-sitio > .wrap > *,body.modo-traspaso > .wrap > *{display:none}
body.modo-sitio > .wrap > #vista-sitio,body.modo-traspaso > .wrap > #vista-traspaso{display:block}
.ts-ir{font-size:.85em;line-height:1.9;color:var(--color-fg-muted);margin:0 0 18px}.ts-ir a{color:var(--color-fg);white-space:nowrap}
.ts-head{font-size:1.6em;line-height:1.2;margin:0 0 6px;max-width:30em}
.ts-do{font-size:.9em;margin:10px 0 0;padding:8px 12px;border-left:3px solid var(--ts-web);background:var(--color-panel);border-radius:0 6px 6px 0}
.ts-do:empty{display:none}
.ts-metodo{margin:8px 0 0;font-size:.85em;color:var(--color-fg-muted)}.ts-metodo summary{cursor:pointer;font-weight:600;color:var(--color-fg)}
.ts-links{columns:2;column-gap:28px;font-size:.92em;padding-left:18px;margin:0 0 20px}.ts-links li{margin-bottom:4px;break-inside:avoid}
@media(max-width:600px){.ts-links{columns:1}}
.ts-post{display:grid;grid-template-columns:7.5em minmax(0,1fr);gap:6px 14px;font-size:.92em}.ts-post b{font-weight:600}
</style>"""

# 16/12 (pedido de Agos): "Sitio web vs. formulario" sale de Pauta y pasa a la solapa "Formulario a Web"
# (pauta.html#formulario-a-web), para que en Pauta se vea primero cómo vienen los leads.
TS_PAUTA_HTML = r"""<div id="vista-traspaso">
  <header>
    <p class="eyebrow">BRUM — Formulario a Web · Pulso (snapshot diario)</p>
    <h1 id="ts-head">Sitio web vs. formulario</h1>
    <p class="lead" id="ts-lead"></p>
    <p class="note">Datos actualizados: <b><!--UPDATED--></b>. Fuentes: Excel de Lu, Meta, Google Ads y GA4.</p>
  </header>
  <!--AVISO-->
  <div class="ts-top">
    <div class="ts-seg" role="group" aria-label="Período"><button type="button" id="ts-p-cerrado" aria-pressed="true"></button><button type="button" id="ts-p-curso" aria-pressed="false"></button></div>
    <div class="ts-legend"><span><i class="ts-sw" style="background:var(--ts-web)"></i>Sitio web, sin Filtrado de Leads (no pasa por el sitio): Google, Oportunidades, Remarketing y Tráfico al sitio</span><span><i class="ts-sw" style="background:var(--ts-form)"></i>Formulario de Meta</span></div>
  </div>
  <div class="ts-sec ts-g3" id="ts-vs"></div>
  <p class="ts-do" id="ts-do-vs"></p>
  <section class="ts-sec">
    <h2>¿Podemos avanzar con el traspaso?</h2>
    <p class="section-note" id="ts-share"></p>
    <div class="ts-stepper" id="ts-stepper"></div>
    <div class="ts-panel ts-gb">
      <div class="ts-gb-head"><b id="ts-gb-title"></b><span class="ts-count" id="ts-gb-count"></span></div>
      <div class="ts-prog" id="ts-prog"></div>
      <div class="ts-conds" id="ts-conds"></div>
      <h3 style="font-size:1em;margin:20px 0 8px">Lo que ya seguimos para las etapas siguientes</h3>
      <div class="ts-conds" id="ts-ahead"></div>
      <div class="ts-key"><span><i class="ts-dot ts-ok"></i>Cumple</span><span><i class="ts-dot ts-warn"></i>Cerca del límite</span><span><i class="ts-dot ts-bad"></i>No cumple</span><span><i class="ts-dot ts-info"></i>Informativo</span><span><i class="ts-dot ts-nd"></i>Sin dato todavía</span></div>
      <div class="ts-verdict" id="ts-verdict"></div>
    </div>
    <p class="ts-do"><b>Qué hacemos:</b> destrabar la medición con Smart (origen de cada lead y su venta en GA4). Sin eso no se puede pasar de etapa.</p>
  </section>
  <section class="ts-sec">
    <h2>Los dos embudos</h2>
    <p class="section-note" id="ts-fun-tag"></p>
    <div class="ts-g2" id="ts-funnels"></div>
    <p class="ts-do" id="ts-fun-warn"></p>
    <p class="note">Leads y ventas: Excel de Lu. Visitas: GA4 para Google y Meta para sus campañas.</p>
  </section>
  <section class="ts-sec">
    <h2>Lado a lado</h2>
    <div class="ts-panel dash-table-wrap"><table class="ts-side" id="ts-side"></table></div>
    <p class="note">Inversión, leads y ventas: Excel de Lu (Remarketing y Tráfico al sitio, de Meta).</p>
  </section>
  <section class="ts-sec">
    <h2>Pauta por campaña</h2>
    <div class="ts-panel dash-table-wrap"><table class="ts-side" id="ts-camp"></table></div>
    <p class="note">Muchas visitas y pocos leads = problema de calidad del tráfico, no de precio.</p>
    <p class="ts-do" id="ts-do-camp"></p>
  </section>
  <!--OPO_ANUNCIOS-->
  <section class="ts-sec" id="post-lead">
    <h2>Qué pasa con el lead</h2>
    <p class="section-note" id="ts-post-tag"></p>
    <div class="ts-panel"><div id="ts-post"></div></div>
    <p class="note">Datos del panel de Smart y del Excel de Lu. El detalle está en la pestaña <a href="comercial.html">Comercial</a>.</p>
    <p class="ts-do"><b>Qué hacemos:</b> el problema no es solo cuánto entra, también cuánto se pierde después. Que los asesores respondan a quien compra en menos de 30 días y armar un seguimiento para los que compran en 1 mes o más.</p>
  </section>
  <section class="ts-sec">
    <h2>Cómo viene el traspaso, mes a mes</h2>
    <div class="ts-g2"><div class="ts-panel"><b>Costo por lead</b><div class="ts-fig" id="ts-c1"></div></div><div class="ts-panel"><b>Costo por venta</b><div class="ts-fig" id="ts-c2"></div></div></div>
    <p class="note">El mes en curso (*) no tiene costo por venta: las ventas se cargan con demora.</p>
    <p class="ts-do"><b>Qué hacemos:</b> revisarlo con cada cierre de mes antes de mover más inversión al sitio.</p>
  </section>
  <details class="ts-metodo">
    <summary>Cómo se calcula</summary>
    <ul>
      <li>Sitio web = Google Ads + Meta Oportunidades + Remarketing + Tráfico al sitio. Quedan afuera Filtrado de Leads y Orgánicas (no pasan por el sitio) y las Campañas 1, 2 y 3 (terminal BYD). Formulario = Meta Formulario Por Marca.</li>
      <li>Inversión, leads y ventas: Excel de Lu (INV x CONCE para el mes en curso, Resumen para el mes cerrado). Es la fuente oficial de leads y ventas. Remarketing y Tráfico al sitio no están en el Excel: su inversión y sus visitas salen de Meta.</li>
      <li>Desde el 15/12 el Excel de Lu separa Oportunidades (solo la campaña "Oportunidades en el sitio web"), Remarketing y Tráfico al sitio, con su inversión, leads y ventas. En los meses en que el Excel todavía no los separaba, Oportunidades y Remarketing van en una sola fila y la inversión de Remarketing y Tráfico al sitio sale de Meta.</li>
      <li>Visitas de pauta: sesiones de GA4 para Google (planilla de Tomás) y visitas a la página registradas por Meta para sus campañas, porque GA4 no separa Meta por campaña. Embudo y tabla usan el mismo total.</li>
      <li>GA4 registra solo una parte de los leads de pauta del Excel (el resto llega sin origen). Por eso las conversiones se calculan con los leads del Excel.</li>
      <li>La venta se lee sobre el último mes cerrado: las del mes en curso se cargan con demora. Con 2 o 3 ventas por mes en el sitio, cada venta mueve mucho los números.</li>
      <li>Etapas 2 y 3: el sitio tiene que traer una proporción de leads de calidad (los que continúan la conversación) igual o mayor que el formulario, con un CPL de hasta 1,3 veces. Se mide cuando Smart mande la calificación de cada lead.</li>
      <li>Meta final (etapa 4, definida por BRUM): de cada 100 leads del sitio, 4 a 5 terminan en venta. Se confirma con leads que tuvieron al menos 60 días para cerrarse y con unos 150 leads acumulados. Hasta entonces se muestra como referencia: solo cuenta las ventas informadas (puede haber leads que nunca respondieron o concesionarios que no avisaron) y las del último mes todavía pueden cerrarse.</li>
      <li>El ancho de cada barra del embudo es proporcional a la raíz del volumen, para que los pasos chicos se vean.</li>
    </ul>
  </details>
</div>"""

TS_INDICE_HTML = r"""<p class="ts-ir" id="indice"><b>Ir a:</b> <a href="#senales">Cómo viene la cuenta</a> · <a href="#objetivo">Avance hacia el objetivo del mes</a> · <a href="#alertas">Campañas con gasto y cero resultados</a> · <a href="#meta">Meta Ads por campaña</a> · <a href="#google">Google Ads por campaña</a> · <a href="#canales">Leads por canal</a> · <a href="#trafico-web">Tráfico pago a la web</a> · <a href="#plan">Plan vs. real por concesionario</a> · <a href="#dealers">CPL por concesionario</a> · <a href="#evolucion">Evolución mes a mes</a></p>"""

TS_MODO_JS = r""" var modo=function(){var h=location.hash;document.body.classList.toggle('modo-sitio',h==='#sitio');document.body.classList.toggle('modo-traspaso',h==='#formulario-a-web')};
 window.addEventListener('hashchange',modo);modo();
"""

TS_SITIO_HTML = r"""<div id="vista-sitio">
  <header>
    <p class="eyebrow">BRUM — Sitio · Pulso (snapshot diario)</p>
    <h1 id="ts-s-head">Cómo navega la gente en el sitio</h1>
    <p class="lead">Todo el que entra al sitio, venga del canal que venga: qué camino usa y dónde se corta.</p>
    <p class="note">Datos actualizados: <b><!--UPDATED--></b>. Fuente: GA4 (planilla de Tomás).</p>
  </header>
  <div class="ts-do" id="ts-s-cambios" style="margin-bottom:18px"></div>
  <!--AVISO-->
  <div class="ts-top"><div class="ts-seg" role="group" aria-label="Período"><button type="button" id="ts-s-cerrado" aria-pressed="true"></button><button type="button" id="ts-s-curso" aria-pressed="false"></button></div></div>
  <section class="ts-sec">
    <h2>¿Quiénes entraron al sitio y qué hicieron?</h2>
    <div class="ts-g2">
      <div class="ts-panel">
        <div class="ts-bigs"><div><span class="ts-lab">Personas (aprox.)</span><b id="ts-who-users"></b></div><div><span class="ts-lab">Sesiones (visitas)</span><b id="ts-who-ses"></b></div></div>
        <div class="ts-lab" style="margin-top:16px">De cada 100 visitas</div>
        <div class="ts-stack" id="ts-who-stack"></div>
        <div class="ts-key" id="ts-who-key"></div>
        <p class="note">Personas es aproximado: quien entra por más de un canal cuenta más de una vez. "Sin interacción" = se fue en menos de 10 segundos sin hacer nada.</p>
      </div>
      <div class="ts-panel">
        <div class="ts-lab">Personas que pasaron por cada parte del sitio</div>
        <div id="ts-who-parts" style="margin-top:12px"></div>
        <p class="note">Quien pasó por dos partes aparece en las dos barras: no se suman.</p>
      </div>
    </div>
    <p class="ts-do"><b>Qué hacemos:</b> la calculadora de patentamiento atrae más gente que el recomendador: probar usarla como puerta de entrada al recomendador y medir antes y después.</p>
  </section>
  <section class="ts-sec">
    <h2>Ruta del visitante</h2>
    <p class="section-note">Qué hace la gente cuando entra al sitio: cuántos se quedan, por dónde entran y a dónde van desde la home. Cada visita entra por una sola puerta.</p>
    <div class="ts-top"><div class="ts-seg" role="group" aria-label="Qué visitas"><button type="button" id="ts-r-todos" aria-pressed="true">Todas las visitas</button><button type="button" id="ts-r-pauta" aria-pressed="false">Solo pauta</button></div></div>
    <div class="ts-flow" id="ts-flow"></div>
    <div class="ts-g2 ts-flow-m" id="ts-ruta"></div>
    <p class="ts-do" id="ts-r-read"></p>
    <h3 class="sub">Qué hicieron según por dónde entraron</h3>
    <p class="section-note">De cada 100 visitas que entraron por cada puerta, cuántas vieron un auto, pasaron a WhatsApp o dejaron un lead.</p>
    <div id="ts-hizo"></div>
    <p class="note">Cuenta visitas. Los leads son los que GA4 pudo asociar a una visita; el dato oficial es el Excel de Lu. "Otras puertas" son herramientas, notas, el recomendador y visitas que GA4 no pudo identificar. El reparto desde la home sale de los clics, por eso va solo en porcentaje.</p>
    <p class="note">GA4 (planilla de Tomás). Solo pauta = Google pago y Meta pago, con Audience Network.</p>
  </section>
  <section class="ts-sec">
    <h2>Catálogo vs. Recomendador IA</h2>
    <div class="ts-g2" id="ts-webfun"></div>
    <p class="note">GA4 cuenta solo la página /recomendador, pero el chat también se usa desde la home y las fichas, y el 20/11 cambió qué cuenta como evento clave. Se está cruzando con el panel de Smart.</p>
    <p class="ts-do"><b>Qué hacemos:</b> no sacar conclusiones sobre el recomendador hasta tener el cruce con el panel de Smart.</p>
  </section>
  <section class="ts-sec">
    <h2>Canal de ingreso y rebote</h2>
    <div class="ts-g2" id="ts-rebote" style="margin-bottom:14px"></div>
    <div class="ts-panel"><div class="ts-crow ts-chead"><span>Canal</span><span class="ts-track" style="visibility:hidden"></span><span class="num">Sesiones</span><span class="num">Rebote</span><span class="num">Leads GA4</span><span class="num">Conversión</span></div><div id="ts-canales"></div></div>
    <p class="note">Leads en GA4 (brum_lead_crm): sirve para comparar canales; el dato oficial de leads es el Excel de Lu. La conversión de cada canal queda baja porque parte de los leads llega "Sin asignar".</p>
    <p class="ts-do" id="ts-do-canal"></p>
  </section>
  <!--SITIO_EXTRA-->
</div>"""

TS_JS = r"""<script>
(function(){
 var T=window.TS;if(!T)return;
 var $=function(i){return document.getElementById(i)};
 var fmt=function(n){return Math.round(n).toLocaleString('es-AR')};
 var pesos=function(n){return n==null||!isFinite(n)?'—':'$'+(n>=1e6?(n/1e6).toLocaleString('es-AR',{maximumFractionDigits:2})+' M':n>=1e5?fmt(n/1000)+' mil':fmt(n))};
 var full=function(n){return n==null||!isFinite(n)?'—':'$'+fmt(n)};
 var pct=function(n){return n==null||!isFinite(n)?'—':n.toLocaleString('es-AR',{maximumFractionDigits:n<1?2:1})+'%'};
 var esc=function(s){return String(s).replace(/[&<>"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})};
 var row=function(c){return '<div class="ts-cond"><span class="ts-dot ts-'+c.s+'"></span><div><b>'+esc(c.t)+'</b><small>'+esc(c.d)+'</small></div><span class="val"><b>'+esc(c.v)+'</b><small>'+esc(c.o)+'</small></span></div>'};
 // semáforo
 var now=T.ahora,et=T.etapas;
 $('ts-stepper').innerHTML=et.map(function(e,i){return '<div class="ts-st '+(i===now?'now':i>now+1?'later':'')+'">'+(i===now?'<span class="here">Estamos acá</span>':'')+'<div class="n">'+e[0]+'</div><div class="nm">'+esc(e[1])+'</div><div class="gate">'+esc(e[2])+'</div></div>'}).join('');
 var met=T.gate.filter(function(c){return c.s==='ok'}).length;
 $('ts-gb-title').textContent=now<et.length-1?'Para pasar a la etapa '+(now+1)+' · '+et[now+1][1]:'Última etapa';
 $('ts-gb-count').textContent=met+' de '+T.gate.length+' condiciones cumplidas';
 $('ts-prog').innerHTML=T.gate.map(function(c){return '<span class="ts-'+c.s+'"></span>'}).join('');
 $('ts-conds').innerHTML=T.gate.map(row).join('');
 $('ts-ahead').innerHTML=T.ahead.map(row).join('');
 $('ts-verdict').textContent=met===T.gate.length?'Se cumplen las condiciones para pasar a la etapa siguiente.':'Seguimos en la etapa '+now+': faltan '+(T.gate.length-met)+' de '+T.gate.length+' condiciones. Mientras tanto seguimos los indicadores de las etapas que vienen.';
 $('ts-share').textContent='Inversión paga que va al sitio: '+pct(T.share[0])+' ('+T.curLabel+'), '+pct(T.share[1])+' ('+T.prevLabel+').';
 // embudo
 var funnel=function(name,col,inv,steps,k){var top=steps[0].v||1,h='';steps.forEach(function(s,i){var w=s.v==null?100:Math.max(3,Math.sqrt(s.v/top)*100);if(i>0){var p=steps[i-1];h+='<div class="ts-drop">'+(p.v&&s.v!=null?'<b>'+pct(s.v/p.v*100)+'</b> '+esc(s.pass||'pasa al paso siguiente')+(s.cnt?' · '+fmt(s.v)+' de '+fmt(p.v)+' leads':''):'&nbsp;')+'</div>'}
  h+='<div class="'+(s.v==null?'ts-pend-bar':'')+'"><div class="ts-fs-row"><span>'+esc(s.l)+'</span><b>'+(s.v==null?'pendiente':fmt(s.v))+'</b></div><div class="ts-fbar'+(s.v===0?' zero':'')+'" style="width:'+(s.v===0?60:w)+'%;background:'+(s.v==null||s.v===0?'':col)+'"></div></div>'});
  return '<div class="ts-panel ts-fun"><h3>'+(col?'<span class="ts-sw" style="background:'+col+'"></span>':'')+esc(name)+'</h3><div class="inv">'+esc(inv)+'</div>'+h+(k?'<div class="ts-kpis">'+k.map(function(x){return '<div>'+esc(x[0])+'<b>'+esc(x[1])+'</b></div>'}).join('')+'</div>':'')+'</div>'};
 var render=function(key){var d=T.V[key],w=d.web,f=d.form,cl=d.cerrado;
  var wc=w.leads?w.inv/w.leads:null,fc=f.leads?f.inv/f.leads:null,wv=w.ventas?w.inv/w.ventas:null,fv=f.ventas?f.inv/f.ventas:null,wr=w.leads?w.ventas/w.leads*100:null,fr=f.leads?f.ventas/f.leads*100:null;
  var card=function(dark,lab,a,b,say){return '<div class="ts-vs'+(dark?' dark':'')+'"><div class="lab">'+esc(lab)+'</div><div class="nums"><span class="w">'+a+'</span><small>vs</small><span class="f">'+b+'</span></div><div class="say">'+esc(say)+'</div></div>'};
  $('ts-vs').innerHTML=card(true,'Costo por venta',cl?pesos(wv):'—',cl?pesos(fv):'—',cl?(wv&&fv?(wv>fv?'Cada venta del sitio costó '+pct((wv/fv-1)*100)+' más':'Cada venta del sitio costó '+pct((1-wv/fv)*100)+' menos'):'Sin ventas suficientes'):'Se lee con el mes cerrado')+
   card(false,'Conversión de lead a venta',cl?pct(wr):'—',cl?pct(fr):'—',cl?fmt(w.ventas)+' ventas del sitio contra '+fmt(f.ventas)+' del formulario':'Se lee con el mes cerrado')+
   card(false,'Costo por lead',full(wc),full(fc),wc&&fc?'El lead del sitio cuesta '+(wc/fc).toLocaleString('es-AR',{maximumFractionDigits:2})+' veces el de formulario':'');
  var veces=function(r){return r.toLocaleString('es-AR',{maximumFractionDigits:1})};
  var mesTxt=d.label.split(' · ')[0].toLowerCase();
  $('ts-head').textContent=cl?(wv&&fv?(wv>=fv?'En '+mesTxt+', cada venta del sitio costó '+veces(wv/fv)+' veces lo que una del formulario':'En '+mesTxt+', cada venta del sitio costó '+pct((1-wv/fv)*100)+' menos que una del formulario'):'En '+mesTxt+' el sitio no tuvo ventas suficientes para comparar'):(wc&&fc?'En '+mesTxt+', cada lead del sitio cuesta '+veces(wc/fc)+' veces el del formulario':'Sitio web vs. formulario');
  $('ts-lead').textContent=cl?'Con pocas ventas por mes en el sitio, cada venta mueve mucho el número.':'Las ventas del mes se cargan con demora: en el mes en curso se lee el costo por lead.';
  $('ts-do-vs').innerHTML=wc&&fc?'<b>Qué hacemos:</b> '+(wc/fc<=1.3?'el lead del sitio está dentro del límite (hasta 1,3 veces el de formulario): se puede sumar inversión al sitio de a poco, mirando la venta.':'todavía no sumar inversión al sitio: el lead del sitio cuesta más de 1,3 veces el de formulario.'):'';
  $('ts-do-camp').innerHTML='<b>Qué hicimos:</b> el 15/12 se sacó Audience Network de Remarketing y de casi todo Oportunidades (etapa 1 del plan), porque trae visitas que casi no dejan leads. Los números de esta tabla son casi todos de antes del cambio.';
  // 16/12 (pedido de Agos): con menos de 10 ventas la conversión no alcanza para comparar
  var pocas=[['El sitio',w],['El formulario',f]].filter(function(x){return x[1].leads&&x[1].ventas<10}).map(function(x){var v=x[1].ventas,l=x[1].leads;
   return x[0]+' tuvo '+(v===0?'0 ventas':v===1?'una sola venta':'solo '+fmt(v)+' ventas')+(v===0?': con una, la conversión sería '+pct(1/l*100):': con una menos la conversión sería '+pct((v-1)/l*100)+' y con una más, '+pct((v+1)/l*100))+'.'});
  $('ts-fun-warn').innerHTML=!cl?'<b>Ojo con las ventas de '+esc(mesTxt)+':</b> se cargan con demora. Para comparar la conversión a venta, mirar el mes cerrado.':pocas.length?'<b>Ojo, son pocas ventas.</b> '+pocas.join(' ')+' Todavía no alcanza para decir cuál convierte mejor.':'';
  $('ts-fun-tag').textContent=d.label+' · sin Campañas 1, 2 y 3 (terminal BYD)';
  $('ts-funnels').innerHTML=funnel('Sitio web','var(--ts-web)','Inversión '+pesos(w.inv),[{l:'Visitas de pauta al sitio · GA4 y Meta',v:w.pauta||null},{l:'Leads de pauta · Excel de Lu',v:w.leads,pass:'de las visitas deja sus datos'},{l:'Ventas de pauta · Excel de Lu',v:w.ventas,pass:'de los leads compra',cnt:true}],[['Costo por lead',full(wc)],['Costo por venta',cl?pesos(wv):'Se lee con el mes cerrado']])+
   funnel('Formulario','var(--ts-form)','Inversión '+pesos(f.inv),[{l:'Abrieron el formulario · clics en Meta',v:f.clics||null},{l:'Leads del formulario · Excel de Lu',v:f.leads,pass:'de los que abren el formulario lo completa'},{l:'Ventas del formulario · Excel de Lu',v:f.ventas,pass:'de los leads compra',cnt:true}],[['Costo por lead',full(fc)],['Costo por venta',cl?pesos(fv):'Se lee con el mes cerrado']]);
  var rows=[['Inversión',full(w.inv),full(f.inv),''],['Llegadas (visitas de pauta / clics al formulario)',w.pauta?fmt(w.pauta):'—',f.clics?fmt(f.clics):'—',''],['Leads',fmt(w.leads),fmt(f.leads),''],['Costo por lead',full(wc),full(fc),wc&&fc?(wc<fc?'w':'f'):''],['Ventas',fmt(w.ventas),fmt(f.ventas),''],['Conversión lead a venta',cl?pct(wr):'—',cl?pct(fr):'—',cl&&wr!=null&&fr!=null?(wr>fr?'w':'f'):''],['Costo por venta',cl?full(wv):'—',cl?full(fv):'—',cl&&wv&&fv?(wv<fv?'w':'f'):'']];
  $('ts-side').innerHTML='<thead><tr><th>'+esc(d.label)+'</th><th style="color:var(--ts-web)">Sitio web</th><th style="color:var(--ts-form)">Formulario</th></tr></thead><tbody>'+rows.map(function(r){return '<tr><td>'+esc(r[0])+'</td><td class="'+(r[3]==='w'?'best':'')+'">'+r[1]+'</td><td class="'+(r[3]==='f'?'best':'')+'">'+r[2]+'</td></tr>'}).join('')+'</tbody>';
  $('ts-camp').innerHTML='<thead><tr><th>Campaña · '+esc(d.label)+'</th><th>Inversión</th><th>Visitas al sitio</th><th>Leads</th><th>CPL</th><th>Ventas</th><th>Costo por venta</th></tr></thead><tbody>'+d.camp.map(function(c){var sub=c[0].charAt(0)==='·';return '<tr'+(sub?' style="color:var(--color-fg-muted)"':'')+'><td>'+esc(c[0])+(c[5]?'<br><small style="color:var(--color-fg-muted)">'+esc(c[5])+'</small>':'')+'</td><td>'+pesos(c[1])+'</td><td>'+(c[2]?fmt(c[2]):'—')+'</td><td>'+(c[3]==null?'—':fmt(c[3]))+'</td><td>'+(c[3]?full(c[1]/c[3]):'—')+'</td><td>'+(c[4]==null?'—':fmt(c[4]))+'</td><td>'+(c[4]&&cl?pesos(c[1]/c[4]):'—')+'</td></tr>'}).join('')+'</tbody>';
  if($('ts-post')){if(T.post){$('ts-post-tag').textContent='Pestaña Comercial · '+T.post.periodo;$('ts-post').innerHTML='<div class="ts-post">'+T.post.items.map(function(x){return '<b>'+esc(x[0])+'</b><span>'+esc(x[1])+'</span>'}).join('')+'</div>'}else{$('ts-post').innerHTML='<p class="note" style="margin:0">Pendiente: hoy no se pudieron leer los datos de la pestaña Comercial.</p>'}}
  ['cerrado','curso'].forEach(function(x){$('ts-p-'+x).setAttribute('aria-pressed',x===key);var b=$('ts-s-'+x);if(b)b.setAttribute('aria-pressed',x===key)});
  sitio(key);
 };
 var rMode='todos',sKey='cerrado';
 var flow=function(R,fue,ent,entT,nav,navT){var f=$('ts-flow');if(!f)return;flowArgs=[R,fue,ent,entT,nav,navT];var W=f.clientWidth,H=f.clientHeight;if(W<500||!R.ses){f.innerHTML='';return}
  var nw=14,gp=10,Rt=Math.min(215,W*.23),Tp=28,k=(H-Tp-12-5*gp-30)/R.ses,sp=W-Rt-nw,xs=[0,sp*.3,sp*.64,sp];
  var band=function(x1,y1,x2,y2,h1,h2,c){var m=(x1+x2)/2;return '<path class="'+c+'" d="M'+x1+','+y1+'C'+m+','+y1+' '+m+','+y2+' '+x2+','+y2+'L'+x2+','+(y2+h2)+'C'+m+','+(y2+h2)+' '+m+','+(y1+h1)+' '+x1+','+(y1+h1)+'Z"/>'};
  var node=function(x,y,h,c){return '<rect class="'+c+'" x="'+x+'" y="'+y+'" width="'+nw+'" height="'+Math.max(2,h)+'" rx="2"/>'};
  var lab=function(x,y,a,b){return '<text x="'+x+'" y="'+y+'">'+esc(a)+'</text><text class="v" x="'+x+'" y="'+(y+17)+'">'+esc(b)+'</text>'};
  var s='',t='',hF=fue*k,hQ=R.eng*k,yQ=Tp+hF+12;
  ['Entraron','¿Se quedaron?','Por dónde entraron',nav&&navT?'Desde la home fueron a':''].forEach(function(h,i){t+='<text class="h" x="'+xs[i]+'" y="14">'+h+'</text>'});
  s+=band(nw,Tp,xs[1],Tp,hF,hF,'fl')+band(nw,Tp+hF,xs[1],yQ,hQ,hQ,'fr')+node(0,Tp,R.ses*k,'nr')+node(xs[1],Tp,hF,'nl')+node(xs[1],yQ,hQ,'nr');
  t+=lab(nw+8,Tp+hF+hQ/2,'Visitas',fmt(R.ses))+lab(xs[1]+nw+8,Tp+hF/2-6,'Se fueron sin interactuar',fmt(fue)+' · '+pct(fue/R.ses*100))+lab(xs[1]+nw+8,yQ+hQ/2-6,'Se quedaron',fmt(R.eng)+' · '+pct(R.eng/R.ses*100));
  if(ent&&entT){var y=yQ,off=0,ly=-99;ent.forEach(function(e){var h=e[1]/entT*hQ;s+=band(xs[1]+nw,yQ+off,xs[2],y,h,h,'fr')+node(xs[2],y,h,'nr');var yl=Math.max(y+h/2-6,ly+38);ly=yl;t+=lab(xs[2]+nw+8,yl,e[0],fmt(e[1])+' · '+pct(e[1]/entT*100));
    if(e[0]==='Home'&&nav&&navT){var tot=H-Tp-30-(nav.length-1)*gp,o=0,yy=Tp,l2=-99,av=Math.min(tot,Math.max(h,tot*.8));nav.forEach(function(n){var q=n[1]/navT,a=q*h,b=q*av;s+=band(xs[2]+nw,y+o,xs[3],yy,a,b,'fh')+node(xs[3],yy,b,'nr');var z=Math.max(yy+b/2-6,l2+38);l2=z;t+=lab(xs[3]+nw+8,z,n[0],pct(q*100)+' de los clics');o+=a;yy+=b+gp})}
    off+=h;y+=h+gp})}
  f.innerHTML='<svg width="'+W+'" height="'+H+'" role="img" aria-label="Ruta del visitante">'+s+t+'</svg>'};
 var flowArgs=null;
 if($('ts-flow')&&window.ResizeObserver)new ResizeObserver(function(){if(flowArgs)flow.apply(null,flowArgs)}).observe($('ts-flow'));
 var ruta=function(){var el=$('ts-ruta');if(!el)return;var R=(T.V[sKey].ruta||{})[rMode]||{};
  ['todos','pauta'].forEach(function(x){$('ts-r-'+x).setAttribute('aria-pressed',x===rMode)});
  var rows=function(a,base,bad){return a.map(function(x){var w=base?x[1]/base*100:0;return '<div class="ts-rrow"><span>'+esc(x[0])+'</span><span class="ts-track"><span class="ts-bar'+(bad&&bad(x[0])?' bad':'')+'" style="width:'+w+'%"></span></span><span class="num">'+fmt(x[1])+' · '+pct(w)+'</span></div>'}).join('')};
  var pend=function(t,tab){return '<div class="ts-pend"><b>Pendiente de datos.</b> '+esc(t)+'<span>Se completa solo cuando esté la pestaña "'+esc(tab)+'" en la planilla de Tomás.</span></div>'};
  var box=function(t,b){return '<div class="ts-panel"><div class="ts-lab" style="margin-bottom:12px">'+esc(t)+'</div>'+b+'</div>'};
  var fue=Math.max(0,(R.ses||0)-(R.eng||0)),ent=R.ent,entT=ent?ent.reduce(function(a,x){return a+x[1]},0):0,nav=R.nav,navT=nav?nav.reduce(function(a,x){return a+x[1]},0):0;
  var h=box(R.ses?'1. De '+fmt(R.ses)+' visitas':'1. Visitas',R.ses?rows([['Se quedaron',R.eng],['Se fueron sin interactuar',fue]],R.ses,function(l){return l.indexOf('Se fueron')===0}):'<p class="note">Sin datos de GA4 en la planilla de Tomás.</p>');
  h+=box('2. Los que se quedaron entraron por',ent&&entT?rows(ent,entT):pend('Por qué página entró cada visita: la home, la ficha de un auto (Oportunidades y Remarketing llevan directo) u otras puertas.','GA4 Llegadas'));
  var mn=T.V[sKey].label;flow(R,fue,ent,entT,nav,navT);
  var hz=R.hizo||[];
  if($('ts-hizo')){var tot=['Todas las puertas',0,0,0,0];hz.forEach(function(x){for(var q=1;q<5;q++)tot[q]+=x[q]});
   var mx=[0,0,0,0,0];hz.forEach(function(x){if(x[1]>=100)for(var q=2;q<5;q++)mx[q]=Math.max(mx[q],x[q]/x[1])});
   var ce=function(x,q,b){var v=x[1]?x[q]/x[1]:0;return '<td class="num">'+(b&&x[1]>=100&&v&&v===mx[q]?'<b style="color:var(--ts-web)">':'<span>')+pct(v*100)+(b&&x[1]>=100&&v&&v===mx[q]?'</b>':'</span>')+' <span style="color:var(--color-fg-muted);font-size:.85em">('+fmt(x[q])+')</span></td>'};
   var tr=function(x,b){return '<tr'+(b?'':' style="font-weight:600"')+'><td>'+esc(x[0])+'</td><td class="num">'+fmt(x[1])+'</td>'+ce(x,2,b)+ce(x,3,b)+ce(x,4,b)+'</tr>'};
   $('ts-hizo').innerHTML=hz.length?'<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Entraron por · '+esc(mn)+'</th><th class="num">Visitas</th><th class="num">Vieron un auto</th><th class="num">Pasaron a WhatsApp</th><th class="num">Dejaron un lead</th></tr></thead><tbody>'+hz.map(function(x){return tr(x,true)}).join('')+tr(tot,false)+'</tbody></table></div>':pend('Qué hizo cada visita según la puerta de entrada.','GA4 Llegadas y acciones');}
  if($('ts-r-read')){var t='<b>Cómo se lee:</b> de '+fmt(R.ses)+' visitas, '+pct(R.ses?fue/R.ses*100:0)+' se fueron sin interactuar.';
   if(ent&&entT){var e0=ent.slice().sort(function(a,b){return b[1]-a[1]})[0];t+=' De las que se quedaron, la puerta más usada fue <b>'+esc(e0[0])+'</b> ('+pct(e0[1]/entT*100)+').'}
   if(nav&&navT){var n0=nav.slice().sort(function(a,b){return b[1]-a[1]})[0],nr=nav.filter(function(x){return x[0]==='Recomendador IA'})[0];t+=' Desde la home, '+pct(n0[1]/navT*100)+' de los clics fue a <b>'+esc(n0[0])+'</b>'+(nr?' y '+pct(nr[1]/navT*100)+' al recomendador':'')+'.'}
   $('ts-r-read').innerHTML=t}
  h+=box('3. Desde la home fueron a (de cada 100 clics)',nav&&navT?rows(nav,navT):pend('A dónde va la gente después de la home: buscador, una ficha, el recomendador, una marca o herramientas.','GA4 Navegación'));
  var k=function(l,v,say){return '<div class="ts-rrow"><span>'+esc(l)+'</span><span class="note" style="margin:0">'+esc(say)+'</span><span class="num"><b>'+(v==null?'pendiente':fmt(v))+'</b></span></div>'};
  h+=box('4. Qué terminaron haciendo',k('Vieron un auto',R.ver,'brum_ver_auto')+k('Pasaron a WhatsApp',R.wa,'ficha y chat')+k('Dejaron un lead',R.lead,'brum_lead_crm')+'<p class="note">Cantidad de eventos del mes.</p>');
  el.innerHTML=h};
 var sitio=function(key){if(!$('ts-canales'))return;sKey=key;ruta();var d=T.V[key],W=d.who,ne=W.ses-W.eng;
  $('ts-who-users').textContent=W.users?'≈'+fmt(W.users):'—';$('ts-who-ses').textContent=W.ses?fmt(W.ses):'—';
  $('ts-who-stack').innerHTML=W.ses?'<span style="width:'+(W.eng/W.ses*100)+'%;background:var(--ts-web)">'+pct(W.eng/W.ses*100)+' con interacción</span><span style="width:'+(ne/W.ses*100)+'%;background:var(--s-bad)">'+pct(ne/W.ses*100)+' sin</span>':'<span style="width:100%;background:var(--color-border-line);color:var(--color-fg-muted)">Sin datos de GA4</span>';
  $('ts-who-key').innerHTML=W.ses?'<span><i class="ts-dot" style="background:var(--ts-web)"></i>Con interacción: '+fmt(W.eng)+' visitas</span><span><i class="ts-dot ts-bad"></i>Entraron y se fueron: '+fmt(ne)+' visitas</span>':'';
  var pm=Math.max.apply(null,W.parts.map(function(p){return p[1]}).concat([1]));
  $('ts-who-parts').innerHTML=W.parts.length?W.parts.map(function(p){return '<div class="ts-prow"><span>'+esc(p[0])+'</span><span class="ts-track"><span class="ts-bar" style="width:'+(p[1]/pm*100)+'%"></span></span><span class="num">'+fmt(p[1])+'</span></div>'}).join(''):'<p class="note">Sin datos de páginas en la planilla de Tomás.</p>';
  var R=d.rec;
  $('ts-webfun').innerHTML=funnel('Catálogo','var(--ts-web)','Buscador (/buscar), marcas y fichas de autos · '+d.label,[{l:'Personas en el buscador',v:R.cat||null},{l:'Vieron una ficha · brum_ver_auto',v:R.verauto},{l:'Pasaron a WhatsApp · brum_unidad_whatsapp',v:R.wacat},{l:'Lead en el CRM · recorrido catálogo',v:R.leadcat}],[['Tráfico directo a una ficha',R.fichadir==null?'pendiente':fmt(R.fichadir)+' visitas']])+
   funnel('Recomendador IA','var(--ts-web)','Guía con el asesor IA (/recomendador) · '+d.label,[{l:'Personas en el recomendador',v:R.recu||null},{l:'Empezaron la charla · brum_chat_inicio',v:R.chatini},{l:'Pasaron a WhatsApp · brum_chat_whatsapp',v:R.warec},{l:'Lead en el CRM · recorrido recomendador',v:R.leadrec}]);
  var rb=function(s,e){return (1-e/s)*100},rc=function(v){return v>=55?'var(--s-bad)':v>=40?'var(--s-warn)':'var(--s-ok)'};
  var cf=function(pre){var c=d.canales.filter(function(x){return x[0].indexOf(pre)===0})[0];return c&&c[1]?rb(c[1],c[4]):null};
  var rg=cf('Google pago'),rm=cf('Meta pago · Facebook'),ra=cf('Meta pago · Audience');
  if($('ts-s-head'))$('ts-s-head').textContent=rg!=null&&rm!=null&&rg<rm?'En '+d.label.split(' · ')[0].toLowerCase()+', Google pago '+(d.cerrado?'fue':'es')+' el tráfico que más se '+(d.cerrado?'quedó':'queda')+': '+pct(rg)+' de rebote contra '+pct(rm)+' de Meta pago':'Cómo navega la gente en el sitio';
  // 16/12 (pedido de Agos): aclarar debajo de los porcentajes los cambios hechos en las campañas. Fechas tomadas de Meta.
  if($('ts-s-cambios')){var mp=d.canales.filter(function(x){return x[0].indexOf('Meta pago · Facebook')===0})[0],ts=d.tras||[0,0],nt=['<b>Para leer estos porcentajes.</b> "Meta pago" son las visitas al sitio que llegan por anuncios de Facebook, Instagram y WhatsApp: sobre todo Oportunidades, Remarketing y, hasta el 20/11, Tráfico al sitio. También entran algunas visitas de los anuncios de formulario.'];
   if(mp&&ts[0]>=100&&mp[1]-ts[0]>=100)nt.push('<b>Tráfico al sitio, pausada el 20/11:</b> trajo '+fmt(ts[0])+' de las '+fmt(mp[1])+' visitas de Meta pago del mes, con '+pct(rb(ts[0],ts[1]))+' de rebote. Sin esa campaña, Meta pago queda en '+pct(rb(mp[1]-ts[0],mp[4]-ts[1]))+'.');
   if(d.mes==='202612'&&ra!=null)nt.push('<b>Audience Network, fuera desde el 15/12:</b> se sacó de Remarketing y de casi todo Oportunidades. Su rebote ('+pct(ra)+') es casi todo de antes del cambio, así que todavía no muestra la mejora.');
   $('ts-s-cambios').innerHTML=nt.map(function(x,i){return '<p style="margin:'+(i?'8px':'0')+' 0 0">'+x+'</p>'}).join('')}
  $('ts-do-canal').innerHTML=rg!=null&&rm!=null?'<b>Qué hacemos:</b> para llevar gente al sitio, priorizar Google y Facebook/Instagram'+(ra!=null?'. Audience Network rebota '+pct(ra)+': se sacó de Remarketing y de casi todo Oportunidades el 15/12.':'.'):'';
  var cm=Math.max.apply(null,d.canales.map(function(c){return c[1]}).concat([1]));
  $('ts-canales').innerHTML=d.canales.length?d.canales.map(function(c){return '<div class="ts-crow"><span>'+esc(c[0])+'</span><span class="ts-track"><span class="ts-bar'+(c[3]==='w'?'':c[3]==='u'?' unk':' q')+'" style="width:'+(c[1]/cm*100)+'%"></span></span><span class="num">'+fmt(c[1])+'</span><span class="num" style="color:'+(c[1]?rc(rb(c[1],c[4])):'')+';font-weight:600">'+(c[1]?pct(rb(c[1],c[4])):'—')+'</span><span class="num">'+fmt(c[2])+'</span><span class="num"><b>'+(c[3]==='u'||!c[1]?'—':pct(c[2]/c[1]*100))+'</b></span></div>'}).join(''):'<p class="note">Sin datos de GA4 en la planilla de Tomás.</p>';
  var sum=function(fl){return d.canales.filter(fl).reduce(function(a,c){return [a[0]+c[1],a[1]+c[4]]},[0,0])};
  var pg=sum(function(c){return c[3]==='w'}),np=sum(function(c){return c[3]!=='w'});
  $('ts-rebote').innerHTML=[['Desde la pauta (Google + Meta)',pg],['Sin pauta (orgánico, directo, redes, IA y otros)',np]].map(function(x){var s=x[1][0],e=x[1][1];return '<div class="ts-vs"><div class="lab">'+esc(x[0])+'</div><div class="nums"><span style="color:'+(s?rc(rb(s,e)):'')+'">'+(s?pct(rb(s,e)):'—')+'</span></div><div class="say">de rebote · '+fmt(s)+' sesiones</div></div>'}).join('');
 };
 // gráficos
 var chart=function(el,a,b){var draw=function(){if(el.clientWidth<120)return;var W=el.clientWidth,H=el.clientHeight,m={l:62,r:16,t:30,b:28},ms=T.evo.map(function(e){return e.mes});
  var all=T.evo.map(function(e){return e[a]}).concat(T.evo.map(function(e){return e[b]})).filter(function(v){return v!=null});if(!all.length){el.innerHTML='<p class="note">Sin datos.</p>';return}
  var max=Math.max.apply(null,all)*1.12,x=function(i){return m.l+(i+.5)*(W-m.l-m.r)/ms.length},y=function(v){return H-m.b-(v/max)*(H-m.t-m.b)},bw=Math.min(26,(W-m.l-m.r)/ms.length/3);
  var s='<rect x="'+m.l+'" y="6" width="10" height="10" rx="2" fill="var(--ts-web)"/><text x="'+(m.l+16)+'" y="15">Sitio web</text><rect x="'+(m.l+90)+'" y="6" width="10" height="10" rx="2" fill="var(--ts-form)"/><text x="'+(m.l+106)+'" y="15">Formulario</text>';
  [0,.5,1].forEach(function(fr){var v=max*fr/1.12;s+='<line x1="'+m.l+'" x2="'+(W-m.r)+'" y1="'+y(v)+'" y2="'+y(v)+'" stroke="var(--color-border-line)"/><text x="'+(m.l-8)+'" y="'+(y(v)+4)+'" text-anchor="end">$'+fmt(v/1000)+' mil</text>'});
  T.evo.forEach(function(e,i){s+='<text x="'+x(i)+'" y="'+(H-8)+'" text-anchor="middle">'+e.mes+'</text>';[[b,-1,'--ts-web'],[a,1,'--ts-form']].forEach(function(q){var v=e[q[0]],cx=x(i)+q[1]*(bw/2+2);if(v==null){s+='<text x="'+cx+'" y="'+(H-m.b-6)+'" text-anchor="middle" font-size="11">s/d</text>';return}s+='<rect x="'+(cx-bw/2)+'" y="'+y(v)+'" width="'+bw+'" height="'+(H-m.b-y(v))+'" rx="3" fill="var('+q[2]+')"/>'})});
  el.innerHTML='<svg viewBox="0 0 '+W+' '+H+'">'+s+'</svg>'};
  if(window.ResizeObserver){new ResizeObserver(draw).observe(el)}else{draw()}};
 chart($('ts-c1'),'fcpl','wcpl');chart($('ts-c2'),'fcpv','wcpv');
 $('ts-p-cerrado').textContent=T.prevLabel;$('ts-p-curso').textContent=T.curLabel;
 if($('ts-s-cerrado')){$('ts-s-cerrado').textContent=T.prevLabel;$('ts-s-curso').textContent=T.curLabel;
  $('ts-s-cerrado').onclick=function(){render('cerrado')};$('ts-s-curso').onclick=function(){render('curso')};
  $('ts-r-todos').onclick=function(){rMode='todos';ruta()};$('ts-r-pauta').onclick=function(){rMode='pauta';ruta()}}
 $('ts-p-cerrado').onclick=function(){render('cerrado')};$('ts-p-curso').onclick=function(){render('curso')};
 render('cerrado');
/*MODO*/
})();
</script>"""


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
    plan_html = render_plan_vs_real(calc_plan_vs_real(excel_rows, excel_values, now))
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
    # 15/12: Lu carga el presupuesto del mes en la pestaña "Presupuesto" de su Excel (presupuesto_values.json).
    # Si está, manda sobre presupuesto.json para el mes que se está mirando.
    try:
        pv = load_optional('presupuesto_values.json', [])
        pres_xl = {}
        for r in pv or []:
            if len(r) < 2:
                continue
            k = str(r[0]).strip().lower()
            v = parse_num(r[1])
            if v is None:
                continue
            if k.startswith('google'):
                pres_xl['google'] = v
            elif k.startswith('meta'):
                pres_xl['meta'] = v
            elif k.startswith('total'):
                pres_xl['total'] = v
            elif k.startswith('cpl') or k.startswith('costo por lead'):
                pres_xl['cpl_objetivo'] = v
        if pres_xl.get('total') or (pres_xl.get('google') and pres_xl.get('meta')):
            pres_xl.setdefault('total', (pres_xl.get('google') or 0) + (pres_xl.get('meta') or 0))
            presupuesto = dict(presupuesto or {})
            previo = presupuesto.get(now.strftime('%Y-%m'))
            if isinstance(previo, dict) and previo.get('cpl_objetivo'):
                pres_xl.setdefault('cpl_objetivo', previo['cpl_objetivo'])
            presupuesto[now.strftime('%Y-%m')] = pres_xl
    except Exception:
        pass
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
    semana_atras = history_week_ago(history, hoy_real.date())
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
    traspaso_html, sitio_html = render_traspaso_y_sitio(excel_values, resumen_values, now, mes_cerrado, updated_at)
    # Visitas pagas al sitio que dejan un lead: mismos números que "Los dos embudos"
    vw = {k: ((TS_V.get(k) or {}).get('web') or {}) for k in ('curso', 'cerrado')}
    def _vl(w):
        return w['leads'] / w['pauta'] * 100 if w.get('pauta') and w.get('leads') is not None else None
    a, b = _vl(vw['curso']), _vl(vw['cerrado'])
    if a is not None:
        signals['visitas'] = {
            'estado': 'nometa', 'label': 'Sin meta', 'texto': pct(a, 2),
            'detalle': '{} leads de {} visitas de pauta al sitio este mes'.format(num(vw['curso']['leads']), num(vw['curso']['pauta']))
                       + ('. En el mes anterior, {}'.format(pct(b, 2)) if b is not None else ''),
            'contexto': 'Google, Oportunidades, Remarketing y Tráfico al sitio. No incluye los formularios de Meta. El embudo completo está en Formulario a Web.'}
    signals_html = render_signals(signals, semana_atras)

    html = TEMPLATE.format(
        traspaso_html=traspaso_html, sitio_html=sitio_html,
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
        plan_html=plan_html,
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
  .sig-head .badge {{ white-space: nowrap; }}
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
  {traspaso_html}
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


  {plan_html}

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
  {sitio_html}
</div>
</body>
</html>
"""

if __name__ == '__main__':
    main()
