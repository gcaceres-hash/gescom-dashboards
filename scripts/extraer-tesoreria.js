// Plata que entro en el mes (Tablero del Director, seccion "Ingresos de dinero").
// Se pega en la consola de Gescom Web (pestana logueada, cualquier pantalla de /start/) durante el ciclo
// "actualizame todo". Usa el reporte de Tesoreria "Movimientos" (id 35e55bf4...), solo lectura.
// Deja el resumen en window.__tes (JSON) para guardarlo en scripts/privado/tesoreria/data.json
// (se cifra con la clave personal: protect-tableros.ps1 -Modo Cifrar -DocsDir scripts/privado -Tableros tesoreria).
//
// Criterio: ingreso = "Importe Ingreso" de Rendicion Reparto (lo que rinden los choferes) + Ingreso (cobros
// cargados en caja) menos las "Anulacion Rendicion" (Importe Egreso negativo). Fecha = fecha del movimiento.
// Empresas de Tesoreria: 1 ELEBES S.A. y 5 LAGOPUELO S.A = blanco; 3 ELEBES y 6 Empresa LAGOPUELO = remito.
window.__tes = null; window.__tesErr = null;
(async () => { try {
  const RS = angular.element(document.body).injector().get('ReportService');
  const ID = '35e55bf4-e4ad-4875-84d5-d2c9f73a2483';
  const iso = d => new Date(d.getTime() + 3 * 3600e3).toISOString();   // medianoche de Argentina en UTC
  const hoy = new Date(); hoy.setHours(0, 0, 0, 0);
  const ini = new Date(hoy.getFullYear(), hoy.getMonth(), 1);
  const iniPrev = new Date(hoy.getFullYear(), hoy.getMonth() - 1, 1);
  const manana = new Date(hoy); manana.setDate(manana.getDate() + 1);
  async function bajar(desde, hasta) {
    const r = await RS.renderReport(ID, { filtersInput: {}, parameters: { fechaIni: iso(desde), fechaFin: iso(hasta), empresaId: 0, cajaId: 0, jornadaRecaudacionId: 0 } });
    const t = JSON.parse(await r.data.text()).datasources[0].table;
    const H = t[0]; const ix = n => H.indexOf(n);
    return t.slice(1).map(r => ({
      op: r[ix('TipoOperacion')], tipo: r[ix('Tipo')] || 'Sin tipo', emp: r[ix('EmpresaCodigo')], fecha: r[ix('Fecha')],
      banco: r[ix('Banco')] || '', caja: r[ix('Caja')] || '', quien: r[ix('Cliente')] || r[ix('Chofer')] || '', coment: r[ix('Comentario')] || '', imp: (+r[ix('Importe Ingreso')] || 0) + (+r[ix('Importe Egreso')] || 0)
    })).filter(x => x.op === 'Rendicion Reparto' || x.op === 'Ingreso' || x.op === 'Anulacion Rendicion');
  }
  const FORMA = t => /efectivo/i.test(t) ? 'Efectivo' : /nave/i.test(t) ? 'NAVE (QR / transferencia Galicia)' : /mercado/i.test(t) ? 'Mercado Pago'
    : /transfer/i.test(t) ? 'Transferencia bancaria' : /e-?cheq/i.test(t) ? 'E-cheq' : /cheque/i.test(t) ? 'Cheque de tercero' : /ret/i.test(t) ? 'Retenciones' : t;
  const GRUPO = f => f === 'Efectivo' ? 'Efectivo' : /cheq/i.test(f) ? 'Cheques' : /Retenc/.test(f) ? 'Otros' : /TICKET/i.test(f) ? 'Otros' : 'Banco y billeteras';
  const EMP = { 1: ['ELEBES', 'Factura'], 5: ['Lago Puelo', 'Factura'], 3: ['ELEBES', 'Remito'], 6: ['Lago Puelo', 'Remito'], 2: ['LCB', 'Otra'] };
  const ORIGEN = op => op === 'Ingreso' ? 'Cobro cargado en caja' : 'Rendicion de reparto';
  function resumir(rows, hastaDia) {
    const sum = (f) => { const o = {}; for (const x of rows) { if (hastaDia && +x.fecha.slice(0, 2) > hastaDia) continue; const k = f(x); o[k] = (o[k] || 0) + x.imp; } return o; };
    const arr = o => Object.entries(o).map(([k, v]) => ({ nombre: k, importe: Math.round(v) })).sort((a, b) => b.importe - a.importe);
    const tot = rows.reduce((a, x) => a + ((hastaDia && +x.fecha.slice(0, 2) > hastaDia) ? 0 : x.imp), 0);
    return {
      total: Math.round(tot),
      anulaciones: Math.round(rows.filter(x => x.op === 'Anulacion Rendicion' && !(hastaDia && +x.fecha.slice(0, 2) > hastaDia)).reduce((a, x) => a + x.imp, 0)),
      porForma: arr(sum(x => FORMA(x.tipo))),
      porGrupo: arr(sum(x => GRUPO(FORMA(x.tipo)))),
      porOrigen: arr(sum(x => ORIGEN(x.op))),
      porEmpresa: arr(sum(x => (EMP[x.emp] || ['Empresa ' + x.emp, 'Otra']).join(' · '))),
      porCircuito: arr(sum(x => (EMP[x.emp] || ['', 'Otra'])[1])),
      porBanco: arr(sum(x => x.banco || (FORMA(x.tipo) === 'Efectivo' ? 'Efectivo (sin banco)' : 'Sin banco informado'))).slice(0, 10),
      formaPorOrigen: arr(sum(x => ORIGEN(x.op) + '|' + FORMA(x.tipo))),
      movimientos: rows.length
    };
  }
  const act = await bajar(ini, manana);
  const prev = await bajar(iniPrev, ini);
  const diaCorte = hoy.getDate();
  const diario = {}; for (const x of act) { const d = x.fecha.split('-').reverse().join('-'); diario[d] = (diario[d] || 0) + x.imp; }
  window.__tes = JSON.stringify({
    generadoEn: new Date().toISOString(),
    mes: `${ini.getFullYear()}-${String(ini.getMonth() + 1).padStart(2, '0')}`,
    corte: `${hoy.getFullYear()}-${String(hoy.getMonth() + 1).padStart(2, '0')}-${String(hoy.getDate()).padStart(2, '0')}`,
    fuente: 'Gescom Web > Tesoreria > Reportes > Movimientos (Rendicion Reparto + Ingreso - Anulacion Rendicion)',
    actual: resumir(act),
    prevMismoDia: resumir(prev, diaCorte),
    prevTotal: resumir(prev),
    grandes: act.filter(x => Math.abs(x.imp) >= 20e6).sort((a, b) => b.imp - a.imp).slice(0, 10).map(x => ({ fecha: x.fecha.split('-').reverse().join('-'), forma: FORMA(x.tipo), origen: ORIGEN(x.op), empresa: (EMP[x.emp] || ['Empresa ' + x.emp, 'Otra']).join(' · '), quien: x.quien, comentario: x.coment, importe: Math.round(x.imp) })),
    diario: Object.entries(diario).sort().map(([fecha, importe]) => ({ fecha, importe: Math.round(importe) }))
  });
} catch (e) { window.__tesErr = String(e && e.stack || e); } })(); 'started'
