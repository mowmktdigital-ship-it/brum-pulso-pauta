// Pestaña Comercial · extracción diaria del panel de Smart Chatting (pre-leads).
// Lee las últimas 6 semanas (de 7 días, terminando ayer) de la lista de pre-leads.
// Se ejecuta en el navegador, con la sesión del panel abierta, parado en cualquier página del panel.
// Devuelve SOLO números agregados: nunca nombres, teléfonos ni ids de personas.
(async () => {
  const pad = n => String(n).padStart(2, '0');
  const iso = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const ayer = new Date(); ayer.setHours(12, 0, 0, 0); ayer.setDate(ayer.getDate() - 1);
  async function leer(desde, hasta) {
    const r = await fetch('/panel/leads?desde=' + desde + '&hasta=' + hasta, { credentials: 'same-origin' });
    if (!r.ok) throw new Error('panel ' + r.status);
    const h = await r.text();
    if (!/Pre-leads/.test(h)) throw new Error('el panel no devolvió la lista (¿sesión vencida?)');
    const t = document.createElement('template'); t.innerHTML = h;
    const filas = [...t.content.querySelectorAll('tbody tr')];
    const vacio = () => ({ escribieron: 0, tocaron_no_escribieron: 0, sin_contactar: 0 });
    const out = { desde, hasta, charlas: filas.length, estrellas: { '3': vacio(), '2': vacio(), '1': vacio(), '0': vacio() }, handoff_enviados: 0, con_origen: 0 };
    const tipoVacio = () => ({ n: 0, escribieron: 0, tocaron_no_escribieron: 0, sin_contactar: 0, tres: 0, estrellas: { '3': vacio(), '2': vacio(), '1': vacio(), '0': vacio() } });
    // 14/12: el panel mezcla charlas con la IA (con mensajes) y consultas sin charla (0 mensajes,
    // casi seguro el botón de WhatsApp de la ficha). Se cuentan por separado.
    out.tipo = { charla: tipoVacio(), consulta: tipoVacio() };
    for (const f of filas) {
      const td = f.querySelectorAll('td');
      const st = f.querySelector('[aria-label*=" de 3"]');
      const n = st ? String(parseInt(st.getAttribute('aria-label'), 10)) : '0';
      const w = td[6] ? td[6].textContent : '';
      const k = /lead #/.test(w) ? 'escribieron' : /Tocó/.test(w) ? 'tocaron_no_escribieron' : 'sin_contactar';
      (out.estrellas[n] || out.estrellas['0'])[k]++;
      const msgs = td[5] ? (parseInt(td[5].textContent, 10) || 0) : 0;
      const tp = out.tipo[msgs > 0 ? 'charla' : 'consulta'];
      tp.n++; tp[k]++; if (n === '3') tp.tres++; (tp.estrellas[n] || tp.estrellas['0'])[k]++;
      const ho = td[7] ? td[7].textContent : '';
      if (!/Enviar hand off/.test(ho)) out.handoff_enviados++;
      const vino = td[4] ? td[4].textContent.trim() : '';
      if (vino && vino !== '—') out.con_origen++;
    }
    const txt = h.replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ');
    const m = txt.match(/Todos \((\d+)\) Escribieron por WhatsApp \((\d+)\) Tocaron el botón y no escribieron \((\d+)\) Sin contactar \((\d+)\)/);
    if (m) out.cabecera = { todos: +m[1], escribieron: +m[2], tocaron_no_escribieron: +m[3], sin_contactar: +m[4] };
    const p = txt.match(/Menos de 30 días (\d+) \d+ % Entre 1 y 3 meses (\d+) \d+ % 4 meses o más (\d+) \d+ % Todavía no lo dijo (\d+)/);
    if (p) out.plazo = { menos_30_dias: +p[1], uno_a_tres_meses: +p[2], cuatro_meses_o_mas: +p[3], no_dijo: +p[4] };
    // La lista del panel muestra hasta 1.000 filas: si llega a ese tope, la semana queda marcada como incompleta.
    out.truncado = filas.length >= 1000;
    return out;
  }
  const semanas = [];
  for (let i = 5; i >= 0; i--) {
    const hasta = new Date(ayer); hasta.setDate(hasta.getDate() - 7 * i);
    const desde = new Date(hasta); desde.setDate(desde.getDate() - 6);
    semanas.push(await leer(iso(desde), iso(hasta)));
  }
  return JSON.stringify({ fuente: 'panel', generado: new Date().toISOString(), semanas });
})()
