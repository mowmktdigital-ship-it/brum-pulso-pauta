// Pestaña Comercial · extracción diaria del Excel de seguimiento de Lu (hoja "INV x CONCE Proyeccion").
// Se ejecuta en el navegador, parado en la planilla (docs.google.com) con la sesión de Google abierta.
// Antes de correrlo, la tarea reemplaza __SHEET_ID__ por el id de la planilla: el id NO va en el repo.
// Devuelve un JSON compacto: solo concesionarios con objetivo y la fila TOTAL (números agregados).
(async () => {
  const id = '__SHEET_ID__';
  const url = '/spreadsheets/d/' + id + '/gviz/tq?tqx=out:csv&headers=0&sheet=' +
    encodeURIComponent('INV x CONCE Proyeccion') + '&range=A1:J90';
  const r = await fetch(url, { credentials: 'same-origin' });
  if (!r.ok) throw new Error('excel ' + r.status);
  const csv = await r.text();
  if (!/CONCESIONARIO/.test(csv)) throw new Error('la hoja no tiene el formato esperado');
  const filas = csv.split('\n').map(l => (l.match(/"((?:[^"]|"")*)"/g) || []).map(c => c.slice(1, -1).replace(/""/g, '"').trim()));
  const num = s => {
    if (s == null) return null;
    const t = String(s).replace(/[$\s%]/g, '');
    if (t === '' || t === '-' || /DIV|N\/A|REF/.test(t)) return null;
    const v = parseFloat(t.replace(/\./g, '').replace(',', '.'));
    return isNaN(v) ? null : v;
  };
  const cab = filas.find(f => f[0] === 'CONCESIONARIO') || [];
  const out = { fuente: 'excel', generado: new Date().toISOString(),
    planilla: document.title.replace(/ - (Hojas de cálculo de Google|Google Sheets)$/, ''),
    dias_transcurridos: num(cab[7]), dias_restantes: num(cab[8]), concesionarios: [], total: null, sin_objetivo: { n: 0, leads: 0 } };
  for (const f of filas) {
    const nombre = f[0];
    if (!nombre || nombre === '-' || nombre === 'CONCESIONARIO') continue;
    const fila = { nombre, objetivo: num(f[1]), leads: num(f[2]), ventas: num(f[4]), proyectado: num(f[6]), inversion: num(f[7]) };
    if (nombre.toUpperCase() === 'TOTAL') { out.total = fila; continue; }
    if (fila.objetivo == null && fila.leads == null) continue;
    if ((fila.objetivo || 0) > 0) out.concesionarios.push(fila);
    else { out.sin_objetivo.n++; out.sin_objetivo.leads += fila.leads || 0; }
  }
  if (!out.total || !out.concesionarios.length) throw new Error('no se encontró la fila TOTAL o los concesionarios');
  return JSON.stringify(out);
})()
