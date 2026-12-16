#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Generador de la pestaña Comercial del tablero BRUM (comercial.html, en la raíz del repo).

Lee, desde comercial/data/ (carpeta ignorada por git, la llena la tarea diaria):
  - panel.json  -> salida de comercial/extract_panel.js (lista de pre-leads del panel de Smart Chatting,
                   últimas 6 semanas, solo números agregados).                                    OBLIGATORIO
  - excel.json  -> salida de comercial/extract_excel.js (Excel de seguimiento de Lu, hoja
                   "INV x CONCE Proyeccion": concesionarios con objetivo y fila TOTAL).            OBLIGATORIO
Y desde comercial/:
  - notas.json  -> registro de cambios de pauta (fecha + texto).                                  opcional
  - objetivos.json -> objetivos por mes, con el nombre del mes de la planilla en minúscula como clave:
                   {"diciembre": {"ventas": 60, "nota": "...", "costo_por_venta_referencia": null}}  opcional

Además escribe comercial/resumen.json con los números que lee el bloque "Qué pasa con el lead" de la
pestaña Pauta (atención, hand off, para nutrir, ventas y pre-leads por tipo).

Si falta un archivo obligatorio, tiene un formato inesperado o es de más de 36 horas, sale con
código distinto de 0 y NO escribe comercial.html (queda publicada la versión anterior).

Uso:  python3 -I comercial/generate.py
"""
import datetime
import html
import json
import os
import sys
from zoneinfo import ZoneInfo

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
DATA = os.path.join(HERE, 'data')
OUT = os.path.join(ROOT, 'comercial.html')
# 14/12 (pedido de Agos): los números que lee el bloque "Qué pasa con el lead" de Pauta, en un archivo
# propio, para no depender de cómo está escrita la página. Se escribe solo si se escribió comercial.html.
OUT_RESUMEN = os.path.join(HERE, 'resumen.json')
TZ = ZoneInfo('America/Argentina/Buenos_Aires')

MAX_EDAD_HORAS = 36

# Umbrales de semáforo. Los de proyección y concesionarios son los mismos que usa la pestaña Pauta,
# para que las dos muestren el mismo estado. Los de atención son una propuesta a validar con Brum.
PROY_VERDE, PROY_AMARILLO = 100.0, 80.0      # % del objetivo de leads proyectado
ATRASADO_PCT = 60.0                          # concesionario "atrasado" (igual que Pauta)
ATENCION_VERDE, ATENCION_AMARILLO = 60.0, 40.0  # % de compradores 3 estrellas que escribió a un asesor

MESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto',
         'septiembre', 'octubre', 'noviembre', 'diciembre']
ESTRELLAS = [('3', '★★★', 'Compra en menos de 30 días'), ('2', '★★', 'Entre 1 y 3 meses'),
             ('1', '★', '4 meses o más'), ('0', '—', 'Todavía no lo dijo')]
ESTADO_LABEL = {'ok': 'Cumple', 'warn': 'Atención', 'bad': 'No cumple', 'nometa': 'Sin meta', 'nodata': 'Sin dato'}


ICONO_ALERTA = ('<svg class="alerta-icono" viewBox="0 0 24 24" width="20" height="20" aria-hidden="true" fill="none" '
                'stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'
                '<path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z"/>'
                '<path d="M12 9v4"/><path d="M12 17h.01"/></svg>')


class DatosInvalidos(Exception):
    pass


# ---------------------------------------------------------------- formato
def esc(s):
    return html.escape('' if s is None else str(s))


def num(v):
    if v is None:
        return '—'
    return '{:,.0f}'.format(v).replace(',', '.')


def pct(v, dec=0):
    if v is None:
        return '—'
    return ('{:.' + str(dec) + 'f}%').format(v).replace('.', ',')


def ratio(a, b):
    return (a / b * 100) if b else None


def ddmm(iso):
    d = datetime.date.fromisoformat(iso)
    return d.strftime('%d/%m')


# ---------------------------------------------------------------- carga y validación
def cargar(nombre, obligatorio=True):
    p = os.path.join(DATA, nombre)
    if not os.path.exists(p):
        if obligatorio:
            raise DatosInvalidos('falta ' + nombre)
        return None
    with open(p, encoding='utf-8') as f:
        return json.load(f)


def edad_horas(iso, ahora):
    t = datetime.datetime.fromisoformat(iso.replace('Z', '+00:00'))
    return (ahora - t).total_seconds() / 3600


def validar(panel, excel, ahora):
    if panel.get('fuente') != 'panel' or not isinstance(panel.get('semanas'), list) or len(panel['semanas']) < 2:
        raise DatosInvalidos('panel.json no tiene el formato esperado')
    for s in panel['semanas']:
        for k in ('desde', 'hasta', 'charlas', 'estrellas', 'handoff_enviados'):
            if k not in s:
                raise DatosInvalidos('panel.json: falta "%s" en una semana' % k)
    if panel['semanas'][-1]['charlas'] <= 0:
        raise DatosInvalidos('panel.json: la última semana no tiene charlas (¿sesión vencida?)')
    if excel.get('fuente') != 'excel' or not excel.get('total') or not excel.get('concesionarios'):
        raise DatosInvalidos('excel.json no tiene el formato esperado')
    if not excel['total'].get('objetivo'):
        raise DatosInvalidos('excel.json: la fila TOTAL no tiene objetivo')
    for nombre, d in (('panel.json', panel), ('excel.json', excel)):
        h = edad_horas(d['generado'], ahora)
        if h > MAX_EDAD_HORAS:
            raise DatosInvalidos('%s tiene %.0f horas: se usa la versión anterior' % (nombre, h))


# ---------------------------------------------------------------- cálculos
def resumen_semana(s):
    est = s['estrellas']
    tot = {'escribieron': 0, 'tocaron_no_escribieron': 0, 'sin_contactar': 0}
    for e in est.values():
        for k in tot:
            tot[k] += e.get(k, 0)
    tres = est.get('3', {})
    t3 = sum(tres.get(k, 0) for k in tot)
    return {
        'desde': s['desde'], 'hasta': s['hasta'], 'charlas': s['charlas'],
        'escribieron': tot['escribieron'], 'tocaron_no': tot['tocaron_no_escribieron'],
        'sin_contactar': tot['sin_contactar'],
        'pct_whatsapp': ratio(tot['escribieron'], s['charlas']),
        'tres_total': t3, 'tres_escribieron': tres.get('escribieron', 0),
        'tres_tocaron_no': tres.get('tocaron_no_escribieron', 0),
        'tres_sin_contactar': tres.get('sin_contactar', 0),
        'pct_tres': ratio(tres.get('escribieron', 0), t3),
        'handoff': s['handoff_enviados'], 'con_origen': s.get('con_origen', 0),
        'nutrir': sum(est.get(k, {}).get(c, 0) for k in ('1', '2') for c in tot),
        'truncado': s.get('truncado', False),
        'tipo': s.get('tipo'),
    }


def estado_proy(p):
    if p is None:
        return 'nodata'
    return 'ok' if p >= PROY_VERDE else 'warn' if p >= PROY_AMARILLO else 'bad'


def estado_atencion(p):
    if p is None:
        return 'nodata'
    return 'ok' if p >= ATENCION_VERDE else 'warn' if p >= ATENCION_AMARILLO else 'bad'


def calc_concesionarios(excel):
    filas = []
    for c in excel['concesionarios']:
        obj = c.get('objetivo') or 0
        if obj <= 0:
            continue
        proy = c.get('proyectado')
        if proy is None:
            proy = c.get('leads') or 0
        p = proy / obj * 100
        filas.append({'nombre': c['nombre'], 'objetivo': obj, 'leads': c.get('leads') or 0,
                      'proyectado': proy, 'pct': p, 'ventas': c.get('ventas'),
                      'estado': 'ok' if p >= 100 else 'warn' if p >= ATRASADO_PCT else 'bad'})
    filas.sort(key=lambda f: -f['pct'])
    return filas


# ---------------------------------------------------------------- piezas HTML
def sig_card(titulo, estado, valor, unidad, detalle, delta, contexto, etiqueta=None):
    etiqueta = etiqueta or ESTADO_LABEL[estado]
    badge_cls = estado if estado in ('ok', 'warn', 'bad') else 'nodata'
    return (f'<div class="sig-card {estado}"><div class="sig-head"><span class="sig-title">{esc(titulo)}</span>'
            f'<span class="badge {badge_cls}">{esc(etiqueta)}</span></div>'
            f'<div class="sig-value">{valor} <span class="sig-unit">{esc(unidad)}</span></div>'
            f'<div class="sig-detail">{detalle}</div>'
            + (f'<span class="sig-delta">{delta}</span>' if delta else '')
            + (f'<div class="sig-context">{contexto}</div>' if contexto else '') + '</div>')


def delta_pp(actual, previo, sube_es_bueno=True):
    if actual is None or previo is None:
        return 'Semana anterior: —'
    d = actual - previo
    cls = '' if abs(d) < 0.5 else ('good' if (d > 0) == sube_es_bueno else 'bad')
    signo = '+' if d > 0 else ''
    return (f'<span class="sig-delta {cls}">Semana anterior: {pct(previo)} '
            f'({signo}{str(round(d)).replace(".", ",")} puntos)</span>')


def mini_chart(titulo, semanas, clave, fmt):
    vals = [s[clave] for s in semanas]
    mx = max([v for v in vals if v is not None] or [1]) or 1
    cols = ''
    for s, v in zip(semanas, vals):
        h = 0 if v is None else max(v / mx * 100, 2)
        cols += (f'<div class="vcol"><span class="vval">{fmt(v)}</span><div class="vbar-track">'
                 f'<div class="vbar" style="height:{h:.1f}%"></div></div>'
                 f'<span class="vlab">{ddmm(s["hasta"])}</span></div>')
    return f'<div class="chart-box mini"><div class="mini-title">{esc(titulo)}</div><div class="vchart">{cols}</div></div>'


def tabla_atencion(sem):
    est = sem['_raw']['estrellas']
    filas = ''
    for k, stars, label in ESTRELLAS:
        e = est.get(k, {})
        esc_, toc, sin = e.get('escribieron', 0), e.get('tocaron_no_escribieron', 0), e.get('sin_contactar', 0)
        tot = esc_ + toc + sin
        strong = ' class="strong"' if k == '3' else ''
        filas += (f'<tr><td{strong}>{stars} <span class="ref">{esc(label)}</span></td><td class="num">{num(tot)}</td>'
                  f'<td class="num">{num(esc_)}</td><td class="num">{num(toc)}</td><td class="num">{num(sin)}</td>'
                  f'<td class="num strong">{pct(ratio(esc_, tot))}</td></tr>')
    filas += (f'<tr class="total-row"><td class="strong">Total</td><td class="num strong">{num(sem["charlas"])}</td>'
              f'<td class="num strong">{num(sem["escribieron"])}</td><td class="num strong">{num(sem["tocaron_no"])}</td>'
              f'<td class="num strong">{num(sem["sin_contactar"])}</td><td class="num strong">{pct(sem["pct_whatsapp"])}</td></tr>')
    return ('<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Intención de compra</th>'
            '<th class="num">Pre-leads</th><th class="num">Escribieron por WhatsApp</th>'
            '<th class="num">Tocaron el botón y no escribieron</th><th class="num">No llegaron a WhatsApp</th>'
            f'<th class="num">% que escribió</th></tr></thead><tbody>{filas}</tbody></table></div>')


def tabla_tipo(sem):
    tp = sem.get('tipo')
    if not tp or not (tp.get('charla', {}).get('n') or tp.get('consulta', {}).get('n')):
        return ('<p class="note">Se completa con la próxima actualización diaria: el panel empieza a separar '
                'charlas con la IA de consultas por ficha desde el 14/12.</p>')
    filas = ''
    for clave, nombre, ref in (('consulta', 'Consulta por ficha', 'sin mensajes de chat'),
                               ('charla', 'Charla con la IA', 'con mensajes')):
        d = tp.get(clave, {})
        tot = d.get('n', 0)
        filas += (f'<tr><td class="strong">{esc(nombre)} <span class="ref">{esc(ref)}</span></td>'
                  f'<td class="num">{num(tot)}</td><td class="num">{pct(ratio(tot, sem["charlas"]))}</td>'
                  f'<td class="num">{num(d.get("escribieron", 0))}</td><td class="num">{num(d.get("tocaron_no_escribieron", 0))}</td>'
                  f'<td class="num">{num(d.get("sin_contactar", 0))}</td><td class="num strong">{pct(ratio(d.get("escribieron", 0), tot))}</td></tr>')
    return ('<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Tipo</th>'
            '<th class="num">Pre-leads</th><th class="num">% del total</th><th class="num">Escribieron por WhatsApp</th>'
            '<th class="num">Tocaron el botón y no escribieron</th><th class="num">No llegaron a WhatsApp</th>'
            f'<th class="num">% que escribió</th></tr></thead><tbody>{filas}</tbody></table></div>')


def tabla_calidad(sem):
    tp = sem.get('tipo')
    if not tp or not any(tp.get(c, {}).get('estrellas') for c in ('consulta', 'charla')):
        return ('<p class="note">Se completa con la próxima actualización diaria: desde el 14/12 el panel separa la intención '
                'de compra por tipo de pre-lead.</p>')
    filas = ''
    for k, stars, label in ESTRELLAS:
        celdas = ''
        for clave in ('consulta', 'charla'):
            d = tp.get(clave, {})
            e = d.get('estrellas', {}).get(k, {})
            tot = sum(e.get(c, 0) for c in ('escribieron', 'tocaron_no_escribieron', 'sin_contactar'))
            celdas += (f'<td class="num">{num(tot)} <span class="ref">{pct(ratio(tot, d.get("n", 0)))}</span></td>'
                       f'<td class="num strong">{pct(ratio(e.get("escribieron", 0), tot))}</td>')
        strong = ' class="strong"' if k == '3' else ''
        filas += f'<tr><td{strong}>{stars} <span class="ref">{esc(label)}</span></td>{celdas}</tr>'
    return ('<div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Intención de compra</th>'
            '<th class="num">Consultas por ficha</th><th class="num">% que escribió</th>'
            '<th class="num">Charlas con la IA</th><th class="num">% que escribió</th></tr></thead>'
            f'<tbody>{filas}</tbody></table></div>')


def barras_concesionarios(filas):
    out = ''
    for f in filas:
        w = min(f['pct'], 150) / 150 * 100
        color = {'ok': 'var(--color-ok)', 'warn': 'var(--color-warn)', 'bad': 'var(--color-bad)'}[f['estado']]
        out += (f'<div class="hbar-row"><span class="hbar-label" title="{esc(f["nombre"])}">{esc(f["nombre"])}</span>'
                f'<div class="bar-track"><div class="bar-fill" style="width:{max(w, 1):.1f}%;background:{color}"></div>'
                f'<div class="goal-mark"></div></div>'
                f'<span class="hbar-value">{num(f["proyectado"])}/{num(f["objetivo"])} · {pct(f["pct"])}</span></div>')
    return out


# ---------------------------------------------------------------- página
PROXIMOS = [
    ('Leads de concesionarios y de terminales', 'El objetivo del mes separado entre concesionarios y terminales (BYD y las que vengan), con su proyección.',
     'Que el CRM marque qué leads son de terminal (Smart Chatting) y el objetivo de terminales (Brum).'),
    ('Del lead a la venta, por canal', 'Para cada canal: leads, contactados, en negociación, vendidos, conversión y días hasta la venta.',
     'Que el CRM guarde de dónde viene cada lead y el estado y la fecha de venta (Smart Chatting y concesionarios).'),
    ('Atención: IA y primer contacto', 'Cuántas consultas resuelve la IA sin asesor y cuánto tarda el primer contacto de un asesor.',
     'Definir qué es una consulta resuelta y registrar la hora del primer contacto (Smart Chatting).'),
    ('Embudo del sitio por origen', 'De las sesiones a la charla, el botón de WhatsApp y el lead, filtrado por Google, Meta u orgánico. Permanencia, scroll, dispositivo, nuevos y recurrentes, videos.',
     'Conectar GA4 y Clarity al tablero (MOW), que el CRM guarde el origen de cada charla (Smart Chatting) y limpiar la medición: marcar lead_whatsapp como evento clave y sacar el leadcollector_submit duplicado.'),
    ('¿Cuánto tráfico hace falta para vender por la web?', 'Con las sesiones y las tasas de conversión del mes, cuántas sesiones hacen falta para el objetivo de ventas por la web y cuánto hay que invertir. Base de noviembre (plan de traspaso): 34.831 sesiones, ≈1% de sesión a lead, ≈1,6% de lead a venta; para 20 ventas por la web hacen falta ≈125.000 sesiones.',
     'Sesiones del mes por origen (GA4, MOW), tasas de sesión a lead con la medición limpia, ventas por origen del lead (CRM), costo por sesión de cada plataforma (MOW) y la meta de tráfico orgánico (Brum).'),
    ('Formulario o sitio: cuánto cuesta cada venta', 'Leads, ventas y costo por venta de la pauta que va a formularios de Meta contra la que lleva gente al sitio. Es el número que justifica pasar la inversión a la web.',
     'Que el CRM distinga si el lead vino de un formulario o del sitio (Smart Chatting) y que se cargue la venta de cada lead (concesionarios).'),
    ('Recorrido por catálogo y ficha', 'Cuántos entran por el listado o directo a una ficha, cuántos usan filtros, qué hacen en la ficha y cuántos pasan al recomendador o al asesor. Sirve para decidir qué filtros sumar y cuándo.',
     'Eventos de vista de listado, uso de filtro, vista de ficha, interacción en la ficha y paso al recomendador desde la ficha (Smart Chatting).'),
    ('Recomendador, botones y búsquedas', 'En qué pregunta se va la gente del recomendador, qué botones se usan más y qué marcas y modelos se buscan.',
     'Un evento por pregunta y por botón, y las búsquedas por marca y modelo (Smart Chatting).'),
    ('Calidad de los leads y ciclo de venta', 'Leads inválidos y duplicados, días entre el lead y la compra, retorno de la inversión y NPS.',
     'Marcar inválidos y duplicados y la fecha de venta (Smart Chatting); valor de cada venta (Brum); encuesta de NPS (próxima etapa).'),
    ('Ventas de los concesionarios prioritarios', 'Las ventas de cada concesionario prioritario contra su objetivo de 3, y qué parte de sus leads contactó.',
     'La lista de concesionarios prioritarios (Brum) y que el concesionario marque en el CRM si contactó al lead.'),
]


def proximos_html():
    return ''.join(f'<div class="prox-card"><h3>{esc(t)}</h3><p>{esc(q)}</p><p class="falta">Falta: {esc(f)}</p></div>'
                   for t, q, f in PROXIMOS)


def construir(panel, excel, notas, ahora, objetivos=None):
    semanas_raw = [s for s in panel['semanas'] if s['charlas'] > 0]
    semanas = []
    for s in semanas_raw:
        r = resumen_semana(s)
        r['_raw'] = s
        semanas.append(r)
    ult, ant = semanas[-1], (semanas[-2] if len(semanas) > 1 else None)
    rango = f'{ddmm(ult["desde"])} al {ddmm(ult["hasta"])}'

    total = excel['total']
    mes = (excel.get('planilla') or '').strip()
    cerrado = (excel.get('dias_restantes') == 0)
    proy_pct = ratio(total.get('proyectado') or total.get('leads') or 0, total['objetivo'])
    conc = calc_concesionarios(excel)
    atrasados = [c for c in conc if c['pct'] < ATRASADO_PCT]
    llegan = [c for c in conc if c['pct'] >= 100]
    medio = [c for c in conc if ATRASADO_PCT <= c['pct'] < 100]
    verbo = 'quedaron' if cerrado else 'proyectan'

    # Señales
    sig = []
    sig.append(sig_card(
        '¿Llegamos al objetivo de leads?', estado_proy(proy_pct), pct(proy_pct),
        'del objetivo' if cerrado else 'proyectado',
        (f'{num(total.get("leads"))} leads de {num(total["objetivo"])} · cierre de {mes.lower() or "mes"}' if cerrado else
         f'{num(total.get("leads"))} leads al día de hoy, {num(total.get("proyectado"))} proyectados a fin de mes, objetivo {num(total["objetivo"])}'),
        None,
        f'{len(atrasados)} de {len(conc)} concesionarios con objetivo {verbo} debajo del {int(ATRASADO_PCT)}% de su meta'))
    sig.append(sig_card(
        '¿Cuántos de los que quieren comprar llegan a un asesor?', estado_atencion(ult['pct_tres']), pct(ult['pct_tres']),
        'de los compradores inmediatos dejó su WhatsApp',
        f'{num(ult["tres_escribieron"])} de {num(ult["tres_total"])} personas que dijeron comprar en menos de 30 días ({rango})',
        delta_pp(ult['pct_tres'], ant and ant['pct_tres']),
        f'{num(ult["tres_tocaron_no"])} tocaron el botón de WhatsApp y no escribieron · {num(ult["tres_sin_contactar"])} no llegaron a WhatsApp. '
        'Los que escriben quedan todos en el CRM con asesor: el resto no dejó cómo contactarlo'))
    sig.append(sig_card(
        '¿Cuántos pre-leads pasan a WhatsApp?', 'nometa', pct(ult['pct_whatsapp']), 'de los pre-leads',
        f'{num(ult["escribieron"])} escribieron por WhatsApp de {num(ult["charlas"])} pre-leads: charlas con la IA y consultas por ficha ({rango})',
        delta_pp(ult['pct_whatsapp'], ant and ant['pct_whatsapp']),
        f'{num(ult["tocaron_no"])} tocaron el botón y no escribieron: son los primeros a recuperar', etiqueta='Sin meta'))
    ho_estado = 'ok' if ult['handoff'] > 0 else 'warn'
    sig.append(sig_card(
        '¿Usamos el hand off del panel?', ho_estado, num(ult['handoff']), 'hand off enviados en la semana',
        f'Sobre {num(ult["charlas"])} pre-leads ({rango})',
        f'Semana anterior: {num(ant["handoff"])}' if ant else None,
        'El hand off le muestra a la persona un mensaje en el chat para seguir por WhatsApp con un asesor',
        etiqueta='En uso' if ult['handoff'] > 0 else 'Sin uso'))
    ventas = total.get('ventas')
    obj_mes = (objetivos or {}).get(mes.lower(), {})
    obj_v = obj_mes.get('ventas')
    if obj_v and ventas is not None:
        avance = ventas / obj_v * 100
        dias_t, dias_r = excel.get('dias_transcurridos'), excel.get('dias_restantes')
        if cerrado or not dias_t:
            esperado = 100.0
        else:
            esperado = dias_t / (dias_t + (dias_r or 0)) * 100
        rel = avance / esperado if esperado else None
        est_v = 'nodata' if rel is None else 'ok' if rel >= 1 else 'warn' if rel >= 0.75 else 'bad'
        det = (f'{pct(avance)} del objetivo' + ('' if cerrado else f'; a esta altura del mes el ritmo pide {pct(esperado)}'))
        sig.append(sig_card(
            '¿Vendemos lo que esperábamos?', est_v, num(ventas), f'ventas de {num(obj_v)}',
            det, None, esc(obj_mes.get('nota') or 'Según el Excel de seguimiento')))
    else:
        sig.append(sig_card(
            'Ventas registradas', 'nometa', num(ventas), 'ventas' + (f' en {mes.lower()}' if mes else ''),
            'Según el Excel de seguimiento, por concesionario', None,
            'Sumamos el semáforo cuando esté definido el objetivo de ventas del mes', etiqueta='Sin meta'))

    inv = total.get('inversion')
    if inv and ventas:
        ref = obj_mes.get('costo_por_venta_referencia')
        cpv = inv / ventas
        est_c = 'nometa' if not ref else ('ok' if cpv <= ref else 'bad')
        sig.append(sig_card(
            '¿Cuánto nos cuesta cada venta?', est_c, '$' + num(cpv), 'por venta' + (f' · {mes.lower()}' if mes else ''),
            f'${num(inv)} de inversión ÷ {num(ventas)} ventas, contando las orgánicas',
            None,
            ('Referencia aceptable: $' + num(ref)) if ref else
            'El costo por venta solo de pauta está en la pestaña Pauta. Falta que Brum defina cuánto es aceptable',
            etiqueta=None if ref else 'Sin meta'))

    # Alerta (16/12): el corte está antes del asesor, en el sitio. Se muestra siempre que haya datos.
    alerta = ''
    if ult['pct_tres'] is not None:
        no_esc = ult['tres_total'] - ult['tres_escribieron']
        tp = ult.get('tipo') or {}
        chat, ficha = tp.get('charla') or {}, tp.get('consulta') or {}
        extra = ''
        if chat.get('n') and ficha.get('n'):
            extra = (f' La consulta por ficha lleva a WhatsApp al {pct(ratio(ficha.get("escribieron", 0), ficha["n"]))} y '
                     f'la charla con la IA al {pct(ratio(chat.get("escribieron", 0), chat["n"]))}.')
        nivel = 'bad' if ult['pct_tres'] < ATENCION_AMARILLO else 'warn' if ult['pct_tres'] < ATENCION_VERDE else ''
        if nivel:
            alerta = (f'<div class="entrega-alerta {nivel}">{ICONO_ALERTA}<span><b>Se pierden en el sitio, no en la atención:</b> '
                      f'{num(no_esc)} de {num(ult["tres_total"])} compradores inmediatos ({pct(ratio(no_esc, ult["tres_total"]))}) '
                      f'no llegaron a dejar su WhatsApp ({rango}). Los que escriben quedan todos con asesor.{extra} '
                      f'Lo que hay que mejorar es cómo conseguimos el contacto: botón de asesor en el chat, hand off y '
                      f'pedir el WhatsApp antes de mandar a la persona a la app.</span></div>')

    # Evolución semanal
    minis = ''.join([
        mini_chart('% de compradores inmediatos que escribió', semanas, 'pct_tres', pct),
        mini_chart('Pre-leads por semana', semanas, 'charlas', num),
        mini_chart('% de pre-leads que pasa a WhatsApp', semanas, 'pct_whatsapp', pct),
        mini_chart('Tocaron el botón y no escribieron', semanas, 'tocaron_no', num),
    ])

    # Nutrición (últimas 4 semanas)
    ult4 = semanas[-4:]
    charlas4 = sum(s['charlas'] for s in ult4)
    nutrir4 = sum(s['nutrir'] for s in ult4)
    d4 = f'{ddmm(ult4[0]["desde"])} al {ddmm(ult4[-1]["hasta"])}'

    notas_html = ''
    for n in sorted(notas or [], key=lambda n: n['fecha'], reverse=True):
        notas_html += f'<tr><td>{ddmm(n["fecha"])}</td><td class="wrap">{esc(n["texto"])}</td></tr>'

    truncado = any(s['truncado'] for s in semanas)
    gen_local = ahora.astimezone(TZ)
    excel_local = datetime.datetime.fromisoformat(excel['generado'].replace('Z', '+00:00')).astimezone(TZ)
    panel_local = datetime.datetime.fromisoformat(panel['generado'].replace('Z', '+00:00')).astimezone(TZ)

    return TEMPLATE.format(
        mes=esc(mes.lower() or MESES[gen_local.month - 1]),
        estado_mes='cerrado' if cerrado else f'día {num(excel.get("dias_transcurridos"))}, quedan {num(excel.get("dias_restantes"))}',
        rango=rango,
        generado=gen_local.strftime('%d/%m/%Y %H:%M'),
        excel_at=excel_local.strftime('%d/%m %H:%M'),
        panel_at=panel_local.strftime('%d/%m %H:%M'),
        alerta=alerta,
        senales=''.join(sig),
        tabla_atencion=tabla_atencion(ult),
        tabla_tipo=tabla_tipo(ult),
        tabla_calidad=tabla_calidad(ult),
        minis=minis,
        n_semanas=len(semanas),
        conc_barras=barras_concesionarios(conc),
        n_llegan=len(llegan), n_medio=len(medio), n_atrasados=len(atrasados), n_conc=len(conc),
        verbo=verbo,
        sin_obj_n=num(excel.get('sin_objetivo', {}).get('n')),
        sin_obj_leads=num(excel.get('sin_objetivo', {}).get('leads')),
        nutrir=num(nutrir4), nutrir_pct=pct(ratio(nutrir4, charlas4)), charlas4=num(charlas4), d4=d4,
        proximos=proximos_html(),
        notas=notas_html or '<tr><td colspan="2" class="alert-empty">Sin cambios registrados.</td></tr>',
        con_origen=num(ult['con_origen']),
        truncado_note=('<p class="note warn-note">Alguna semana llegó al tope de 1.000 filas de la lista del panel: '
                       'puede estar incompleta.</p>' if truncado else ''),
        atencion_verde=int(ATENCION_VERDE), atencion_amarillo=int(ATENCION_AMARILLO),
        proy_verde=int(PROY_VERDE), proy_amarillo=int(PROY_AMARILLO), atrasado=int(ATRASADO_PCT),
    )


TEMPLATE = r"""<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex">
<title>Pulso Comercial BRUM</title>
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
  a {{ color: inherit; }}

  .dash-table-wrap {{ overflow-x: auto; }}
  table.pulso-table {{ width: 100%; border-collapse: collapse; font-size: 0.9em; font-variant-numeric: tabular-nums; }}
  table.pulso-table th, table.pulso-table td {{ text-align: left; padding: 8px 10px; border-bottom: 1px solid var(--color-border-line); white-space: nowrap; }}
  table.pulso-table th {{ color: var(--color-fg-muted); font-weight: 600; font-size: 0.75em; text-transform: uppercase; letter-spacing: 0.5px; white-space: normal; }}
  table.pulso-table td.num, table.pulso-table th.num {{ text-align: right; }}
  table.pulso-table td.wrap {{ white-space: normal; }}
  table.pulso-table td.strong {{ font-weight: 600; }}
  table.pulso-table .ref {{ color: var(--color-fg-muted); font-size: 0.85em; }}
  table.pulso-table tr.total-row td {{ background: var(--color-panel); }}

  .badge {{ display: inline-block; padding: 0.15em 0.6em; border-radius: 999px; font-size: 0.78em; font-weight: 600; white-space: nowrap; }}
  .badge.ok {{ background: color-mix(in srgb, var(--color-ok) 18%, transparent); color: var(--color-ok); }}
  .badge.warn {{ background: color-mix(in srgb, var(--color-warn) 18%, transparent); color: var(--color-warn); }}
  .badge.bad {{ background: color-mix(in srgb, var(--color-bad) 18%, transparent); color: var(--color-bad); }}
  .badge.nodata {{ background: var(--color-border-line); color: var(--color-fg-muted); }}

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

  .entrega-alerta {{ border-radius: 10px; padding: 12px 16px; font-weight: 500; font-size: 0.95em; margin-bottom: 24px; display: flex; gap: 10px; align-items: flex-start; }}
  .alerta-icono {{ flex: none; margin-top: 1px; }}
  .entrega-alerta.bad {{ background: color-mix(in srgb, var(--color-bad) 15%, transparent); color: var(--color-bad); border: 1px solid var(--color-bad); }}
  .entrega-alerta.warn {{ background: color-mix(in srgb, var(--color-warn) 15%, transparent); color: var(--color-warn); border: 1px solid var(--color-warn); }}

  .chart-box {{ background: var(--color-panel); border: 1px solid var(--color-border-line); border-radius: 10px; padding: 16px; margin-bottom: 14px; }}
  .minis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(22em, 1fr)); gap: 14px; }}
  .chart-box.mini {{ margin-bottom: 0; }}
  .mini-title {{ font-size: 0.8em; color: var(--color-fg-muted); font-weight: 600; text-transform: uppercase; letter-spacing: 0.5px; margin-bottom: 10px; }}
  .vchart {{ display: flex; gap: 6px; align-items: flex-end; height: 120px; }}
  .vcol {{ flex: 1; display: flex; flex-direction: column; align-items: center; gap: 4px; height: 100%; }}
  .vbar-track {{ flex: 1; width: 100%; display: flex; align-items: flex-end; }}
  .vbar {{ width: 100%; background: var(--color-fg-muted); border-radius: 4px 4px 0 0; min-height: 2px; }}
  .vcol:last-child .vbar {{ background: var(--color-fg); }}
  .vval {{ font-size: 0.68em; font-variant-numeric: tabular-nums; white-space: nowrap; }}
  .vlab {{ font-size: 0.72em; color: var(--color-fg-muted); }}

  .hbar-row {{ display: grid; grid-template-columns: 14em 1fr 8.5em; gap: 10px; align-items: center; margin-bottom: 8px; font-size: 0.85em; }}
  .hbar-label {{ color: var(--color-fg-muted); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }}
  .hbar-value {{ text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }}
  .bar-track {{ position: relative; height: 10px; border-radius: 999px; background: var(--color-border-line); }}
  .bar-fill {{ position: absolute; left: 0; top: 0; height: 100%; border-radius: 999px; }}
  .goal-mark {{ position: absolute; left: 66.67%; top: -4px; width: 2px; height: 18px; background: var(--color-fg); }}
  .legend {{ display: flex; flex-wrap: wrap; gap: 8px 20px; margin-top: 10px; font-size: 0.8em; color: var(--color-fg-muted); align-items: baseline; }}
  .kpis {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(13em, 1fr)); gap: 14px; }}
  .kpi-card {{ background: var(--color-panel); border: 1px solid var(--color-border-line); border-radius: 10px; padding: 16px; display: flex; flex-direction: column; gap: 4px; }}
  .kpi-label {{ font-size: 0.8em; color: var(--color-fg-muted); }}
  .kpi-value {{ font-family: var(--font-serif); font-size: 1.9em; font-variant-numeric: tabular-nums; line-height: 1.1; }}
  .kpi-sub {{ font-size: 0.8em; color: var(--color-fg-muted); }}
  .alert-empty {{ color: var(--color-fg-muted); font-size: 0.9em; font-style: italic; }}
  .maqueta-link {{ display: inline-block; margin-top: 8px; font-size: 0.88em; font-weight: 600; }}
  .prox {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(16em, 1fr)); gap: 14px; }}
  .prox-card {{ border: 1px dashed var(--color-border-line); border-radius: 10px; padding: 14px 16px; display: flex; flex-direction: column; gap: 6px; }}
  .prox-card h3 {{ font-family: var(--font-serif); font-weight: 400; font-size: 1.05em; margin: 0; }}
  .prox-card p {{ margin: 0; font-size: 0.85em; }}
  .prox-card .falta {{ color: var(--color-fg-muted); font-size: 0.8em; border-top: 1px solid var(--color-border-line); padding-top: 6px; margin-top: auto; }}

  details.methodology {{ background: var(--color-panel); border: 1px solid var(--color-border-line); border-radius: 10px; padding: 16px; }}
  details.methodology summary {{ cursor: pointer; font-weight: 600; }}
  details.methodology ul {{ margin: 10px 0 0; padding-left: 1.2em; }}
  details.methodology li {{ margin-bottom: 6px; color: var(--color-fg-muted); font-size: 0.9em; }}
  footer {{ color: var(--color-fg-muted); font-size: 0.8em; margin-top: 24px; }}

  @media (max-width: 600px) {{
    .hbar-row {{ grid-template-columns: 1fr 7.5em; }}
    .hbar-row .bar-track {{ grid-column: 1 / -1; grid-row: 2; }}
  }}
</style>
</head>
<body>
<div class="wrap">
  <header>
    <p class="eyebrow">BRUM — Comercial · Pulso (snapshot diario)</p>
    <h1>Pulso Comercial</h1>
    <p class="lead">Cómo vienen los leads del mes, la atención a quienes quieren comprar y los concesionarios.</p>
    <p class="note">Mes: <b>{mes}</b> ({estado_mes}). Semana analizada: <b>{rango}</b>.
      Esta página se regenera automáticamente una vez por día con el panel de Smart Chatting y el Excel de seguimiento.
      La inversión, el costo por lead y el costo por venta están en la pestaña Pauta.</p>
    <p class="note">Datos actualizados: <b>{generado}</b> · Excel al {excel_at} · panel al {panel_at}</p>
    {truncado_note}
    <a class="maqueta-link" href="comercial/maqueta.html" target="_blank" rel="noopener">Ver cómo va a quedar esta pestaña con todos los datos (maqueta con ejemplos) →</a>
  </header>

  {alerta}

  <section id="senales">
    <h2>Cómo viene lo comercial</h2>
    <div class="signals">{senales}</div>
  </section>

  <section id="atencion">
    <h2>¿A quiénes atendió un asesor?</h2>
    <p class="section-note">Pre-leads del sitio de la última semana ({rango}), según cuándo dijo la persona que piensa comprar.
      Un pre-lead es una charla con la IA o una consulta por ficha sin charla.
      "Escribieron" son los que siguieron por WhatsApp y ya están en el CRM.</p>
    {tabla_atencion}
  </section>

  <section id="tipo">
    <h2>Charla con la IA o consulta por ficha</h2>
    <p class="section-note">El panel de Smart cuenta como pre-lead tanto la charla con la IA como la consulta que no tiene mensajes de chat
      (casi seguro, el botón de WhatsApp de la ficha de una unidad; a confirmar con Smart). Última semana ({rango}).</p>
    {tabla_tipo}
    <h3 style="font-family: var(--font-serif); font-weight: 400; font-size: 1.05em; margin: 18px 0 6px">Calidad del lead por origen</h3>
    <p class="section-note">Intención de compra que declara cada pre-lead, y qué parte de cada grupo escribió a un asesor. Con intención parecida,
      la diferencia en el paso a WhatsApp habla del recorrido, no de la calidad de la persona.</p>
    {tabla_calidad}
  </section>

  <section id="evolucion">
    <h2>Evolución semanal</h2>
    <p class="section-note">Últimas {n_semanas} semanas de 7 días, terminando ayer. La barra más oscura es la última semana.</p>
    <div class="minis">{minis}</div>
  </section>

  <section id="concesionarios">
    <h2>Concesionarios: leads contra objetivo</h2>
    <p class="section-note">{n_llegan} de {n_conc} concesionarios con objetivo {verbo} en su meta o arriba, {n_medio} entre el {atrasado}% y el 99%
      y {n_atrasados} debajo del {atrasado}%. La línea marca el 100% del objetivo. Fuente: Excel de seguimiento (proyección a fin de mes).</p>
    <div class="chart-box">{conc_barras}
      <div class="legend"><span><span class="badge ok">Llega</span> 100% o más</span>
        <span><span class="badge warn">Cerca</span> entre {atrasado}% y 99%</span>
        <span><span class="badge bad">Atrasado</span> menos del {atrasado}%</span></div>
    </div>
    <p class="note">Además hay {sin_obj_n} concesionarios sin objetivo cargado, que suman {sin_obj_leads} leads.</p>
  </section>

  <section id="nutricion">
    <h2>Leads para nutrir</h2>
    <div class="kpis">
      <div class="kpi-card"><span class="kpi-label">Compran en 1 mes o más</span><span class="kpi-value">{nutrir}</span>
        <span class="kpi-sub">{nutrir_pct} de {charlas4} pre-leads · {d4}</span></div>
      <div class="kpi-card"><span class="kpi-label">Qué hacemos con ellos</span>
        <span class="kpi-sub">Son personas que todavía no están para comprar. La propuesta es acompañarlas con contenido
        hasta que estén listas, y contactar a los leads 30 días después del hand off al concesionario para saber si compraron.</span></div>
    </div>
  </section>

  <section id="proximamente">
    <h2>Lo que se suma a esta pestaña</h2>
    <p class="section-note">Bloques que pidió Brum y que todavía no tienen datos. Cada uno se completa solo apenas llegue la fuente que se indica.</p>
    <div class="prox">{proximos}</div>
  </section>

  <section id="notas">
    <h2>Notas de cambios</h2>
    <p class="section-note">Cambios en la pauta o en la medición que explican saltos en los números.</p>
    <div class="dash-table-wrap"><table class="pulso-table"><thead><tr><th>Fecha</th><th>Cambio</th></tr></thead><tbody>{notas}</tbody></table></div>
  </section>

  <section id="metodologia">
    <details class="methodology">
      <summary>Cómo se construye este pulso</summary>
      <ul>
        <li><b>Atención y pre-leads:</b> lista de pre-leads del panel de Smart Chatting, por semana de 7 días. "Escribieron" = la persona siguió por WhatsApp (tiene lead en el CRM); "tocaron el botón y no escribieron" y "no llegaron a WhatsApp" salen de la misma lista: son personas que no dejaron su contacto, no leads sin atender (todos los leads del CRM tienen asesor). Solo se publican totales: ningún dato de personas.</li>
        <li><b>Compradores inmediatos:</b> los que dijeron en la charla que compran en menos de 30 días (3 estrellas). Semáforo propuesto, a validar con Brum: verde desde {atencion_verde}% que escribe a un asesor, amarillo desde {atencion_amarillo}%, rojo debajo.</li>
        <li><b>Objetivo de leads:</b> fila TOTAL de la hoja "INV x CONCE Proyeccion" del Excel de seguimiento. Usa la misma proyección y los mismos umbrales que la pestaña Pauta (verde desde {proy_verde}%, amarillo desde {proy_amarillo}%), para que las dos pestañas muestren el mismo número.</li>
        <li><b>Concesionarios:</b> proyección a fin de mes contra el objetivo de cada uno. Atrasado = menos del {atrasado}% del objetivo, el mismo criterio que Pauta.</li>
        <li><b>Leads para nutrir:</b> pre-leads de las últimas 4 semanas que dijeron comprar en 1 mes o más (1 y 2 estrellas).</li>
        <li><b>Qué sumamos próximamente:</b> el origen de cada lead en el CRM (esta semana, {con_origen} pre-leads lo traen), el estado de venta de cada lead para medir conversión por canal, y las sesiones del sitio de GA4 para completar el funnel.</li>
      </ul>
    </details>
  </section>

  <footer>Pulso Comercial BRUM · snapshot generado automáticamente por MOW Digital · no requiere inicio de sesión</footer>
</div>
</body>
</html>
"""


def construir_resumen(panel, excel, ahora, objetivos=None):
    r1 = lambda v: None if v is None else round(v, 1)
    semanas = [resumen_semana(s) for s in panel['semanas'] if s['charlas'] > 0]
    ult, ult4 = semanas[-1], semanas[-4:]
    total = excel['total']
    mes = (excel.get('planilla') or '').strip().lower()
    cerrado = (excel.get('dias_restantes') == 0)
    ventas = total.get('ventas')
    obj_v = (objetivos or {}).get(mes, {}).get('ventas')
    dias_t, dias_r = excel.get('dias_transcurridos'), excel.get('dias_restantes')
    ritmo = None if cerrado or not dias_t else dias_t / (dias_t + (dias_r or 0)) * 100
    pre4 = sum(s['charlas'] for s in ult4)
    nut4 = sum(s['nutrir'] for s in ult4)
    tipo = {}
    for clave, d in (ult.get('tipo') or {}).items():
        tipo[clave] = {'pre_leads': d.get('n', 0), 'escribieron': d.get('escribieron', 0),
                       'tocaron_no_escribieron': d.get('tocaron_no_escribieron', 0),
                       'sin_contactar': d.get('sin_contactar', 0),
                       'pct_escribio': r1(ratio(d.get('escribieron', 0), d.get('n', 0))),
                       'tres_estrellas': d.get('tres', 0)}
    return {
        'version': 1,
        'generado': ahora.isoformat().replace('+00:00', 'Z'),
        'panel_al': ddmm(panel['generado'][:10]),
        'semana': {'desde': ult['desde'], 'hasta': ult['hasta'], 'texto': f'{ddmm(ult["desde"])} al {ddmm(ult["hasta"])}'},
        'atencion': {'compran_menos_30_dias': ult['tres_total'], 'escribieron': ult['tres_escribieron'],
                     'pct_escribio': r1(ult['pct_tres']), 'tocaron_no_escribieron': ult['tres_tocaron_no'],
                     'sin_contactar': ult['tres_sin_contactar']},
        'pre_leads': {'total': ult['charlas'], 'escribieron': ult['escribieron'], 'pct_escribio': r1(ult['pct_whatsapp']),
                      'por_tipo': tipo or None},
        'hand_off': {'enviados': ult['handoff'], 'pre_leads': ult['charlas']},
        'nutrir': {'leads': nut4, 'pct': r1(ratio(nut4, pre4)), 'pre_leads': pre4,
                   'desde': ult4[0]['desde'], 'hasta': ult4[-1]['hasta'],
                   'texto': f'{ddmm(ult4[0]["desde"])} al {ddmm(ult4[-1]["hasta"])}'},
        'ventas': {'mes': mes or None, 'cerrado': cerrado, 'ventas': ventas, 'objetivo': obj_v,
                   'pct_objetivo': r1(ratio(ventas, obj_v)) if obj_v and ventas is not None else None,
                   'ritmo_pide_pct': r1(ritmo)},
    }


def main():
    ahora = datetime.datetime.now(datetime.timezone.utc)
    try:
        panel = cargar('panel.json')
        excel = cargar('excel.json')
        validar(panel, excel, ahora)
        obj_p = os.path.join(HERE, 'objetivos.json')
        objetivos = json.load(open(obj_p, encoding='utf-8')) if os.path.exists(obj_p) else {}
        notas_p = os.path.join(HERE, 'notas.json')
        notas = json.load(open(notas_p, encoding='utf-8')) if os.path.exists(notas_p) else []
        pagina = construir(panel, excel, notas, ahora, objetivos)
        resumen = construir_resumen(panel, excel, ahora, objetivos)
    except (DatosInvalidos, KeyError, ValueError, TypeError) as e:
        print('ERROR: no se publica comercial.html: %s' % e, file=sys.stderr)
        return 2
    tmp = OUT + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        f.write(pagina)
    os.replace(tmp, OUT)
    tmp = OUT_RESUMEN + '.tmp'
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump(resumen, f, ensure_ascii=False, indent=1)
    os.replace(tmp, OUT_RESUMEN)
    print('OK: comercial.html generado (%d bytes) y comercial/resumen.json' % len(pagina.encode('utf-8')))
    return 0


if __name__ == '__main__':
    sys.exit(main())
