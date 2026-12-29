/*
 * Finanzas › Flujo de Caja: flujo mensual de las gestoras e inversoras, actualizado cada semana y
 * proyectado a 3 meses (caja corriente). Se lee del Excel «Flujo Final»:
 *   - «FLUJO SEMANAL 52S»: ingresos y egresos por concepto y semana (lunes), saldo inicial / final,
 *     origen del saldo (caja real o proyectado), deuda con inversionistas y saldos reales por empresa.
 *     Los bloques de inmobiliarias son informativos y no se leen (el negocio son las gestoras).
 *   - «BD MOVIMIENTOS»: los movimientos en estado Proyectado (próximos pagos y cobros).
 *   - «CATALOGO»: fecha de hoy. La UF del día sale de la hoja semanal.
 * No tiene base de datos: cada archivo reemplaza al anterior.
 */
;(function (MDA) {
  const { U, F, X, Charts } = MDA
  const { esc } = U
  const { txt, num, toIso } = X
  const H = (v) => X.looseHeader(v)

  const C = {
    ing: 'var(--bi-b, #0f8a6c)',
    egr: 'var(--bi-neg, #c2410c)',
    a: 'var(--bi-a, #4f7bc7)',
    ctx: 'var(--bi-ctx, #dbe3ef)',
    gest: 'var(--acc, #00327a)',
    inv: 'var(--ap-reclas, #e39b4f)',
    ffmm: 'var(--bi-b, #0f8a6c)',
  }

  const esFecha = (v) => (typeof v === 'number' && v > 30000 && v < 80000) || v instanceof Date
  const esFFMM = (s) => /ffmm|fondos?\s+mutuos?/i.test(s)
  /** «Total gastos de administración» → «Gastos de administración». */
  const grupoDe = (s) => {
    const t = txt(s)
      .replace(/^(sub)?total(es)?\s+/i, '')
      .replace(/\beerr\b/gi, 'EERR')
    return t.charAt(0).toUpperCase() + t.slice(1)
  }
  const esInversora = (emp) => /inversi(o|ó)n/i.test(emp)

  function parse(wb, fileName) {
    const pre = fileName ? fileName + ': ' : ''
    const sn = wb.SheetNames.find((n) => /flujo\s*semanal/i.test(n) && !/\buf\b/i.test(n))
    if (!sn) throw new X.ParseError(pre + 'no se encontró la hoja «FLUJO SEMANAL 52S». Sube el Excel del Flujo de Caja (Flujo_Final_dd.mm.aaaa).')
    const g = X.sheetGrid(wb, sn)

    // encabezado: «Concepto» y las fechas (lunes) de cada semana
    let hr = -1
    let cB = 1
    let cols = []
    for (let i = 0; i < Math.min(g.length, 40) && hr < 0; i++) {
      const row = g[i] || []
      const jc = row.findIndex((c) => H(c) === 'CONCEPTO')
      if (jc < 0) continue
      const ds = []
      row.forEach((c, j) => j > jc && esFecha(c) && ds.push(j))
      if (ds.length >= 4) {
        hr = i
        cB = jc
        cols = ds
      }
    }
    if (hr < 0) throw new X.ParseError(pre + 'la hoja «' + sn + '» no tiene la fila «Concepto» con las semanas.')
    const cA = cB - 1
    const cN = cB + 1
    const lunes = cols.map((j) => toIso(g[hr][j]))

    let uf = 0
    for (let i = 0; i < hr; i++) {
      const row = g[i] || []
      const k = row.findIndex((c) => /^uf\s+del\s+d/i.test(txt(c)))
      if (k >= 0) uf = num(row.slice(k + 1).find((c) => typeof c === 'number'))
    }

    const sem = lunes.map((l) => ({ t: 'sem', lunes: l, mes: l.slice(0, 7), lbl: '', ini: 0, fin: 0, neto: 0, origen: '', deuda: null, cajas: {}, ffmm: null }))
    const lin = []
    let pend = []
    let totIng = null
    let totEgr = null
    for (let i = hr + 1; i < g.length; i++) {
      const row = g[i] || []
      const a = txt(row[cA])
      const b = txt(row[cB])
      const n = txt(row[cN])
      // los bloques de inmobiliarias son informativos: no suman al flujo de las gestoras
      if (/inmobiliari/i.test(a) && !b) break
      if (/inmobiliari/i.test(a) && /informativ/i.test(b)) break
      const vals = cols.map((j) => row[j])
      const vn = vals.map((v) => (X.hasValue(v) ? num(v) : null))
      const hb = H(b)
      if (hb === 'SEMANA') vals.forEach((v, k) => (sem[k].lbl = txt(v)))
      else if (/^MES/.test(hb)) vals.forEach((v, k) => esFecha(v) && (sem[k].mes = toIso(v).slice(0, 7)))
      else if (/^(ingreso|egreso)$/i.test(n) && b) {
        const r = { t: 'lin', tipo: /^ingreso/i.test(n) ? 'ing' : 'egr', con: b, grupo: '', ffmm: esFFMM(b), v: vn.map((x) => x || 0) }
        lin.push(r)
        pend.push(r)
      } else if (/^subtotal$/i.test(n)) {
        for (const r of pend) r.grupo = grupoDe(b)
        pend = []
      } else if (/^total$/i.test(n) && /ingreso/i.test(b)) totIng = vn.map((x) => x || 0)
      else if (/^total$/i.test(n) && /egreso/i.test(b)) totEgr = vn.map((x) => x || 0)
      else if (/^saldo$/i.test(n) && /deuda|pr(e|é)stamo/i.test(b)) vn.forEach((x, k) => (sem[k].deuda = x))
      else if (/^FLUJONETO/.test(hb)) vn.forEach((x, k) => (sem[k].neto = x || 0))
      else if (hb === 'SALDOINICIAL') vn.forEach((x, k) => (sem[k].ini = x || 0))
      else if (/^SALDOFINALACUMULADO/.test(hb)) vn.forEach((x, k) => (sem[k].fin = x || 0))
      else if (/^ORIGEN/.test(hb)) vals.forEach((v, k) => (sem[k].origen = /real/i.test(txt(v)) ? 'real' : txt(v) ? 'proy' : ''))
      else if (/^saldo\s+caja$/i.test(n) && b) vn.forEach((x, k) => x != null && (sem[k].cajas[b] = x))
      else if (/^saldo\s+ffmm$/i.test(n)) vn.forEach((x, k) => x != null && (sem[k].ffmm = x))
    }
    for (const r of pend) r.grupo = r.tipo === 'ing' ? 'Ingresos' : 'Otros egresos'
    if (!lin.length) throw new X.ParseError(pre + 'la hoja «' + sn + '» no tiene conceptos de ingreso o egreso.')
    // control: la suma de los conceptos debe dar los totales de la hoja
    const dif = (tot, tipo) => (tot ? Math.max(...tot.map((t, k) => Math.abs(t - lin.filter((r) => r.tipo === tipo).reduce((s, r) => s + r.v[k], 0)))) : 0)
    const descuadre = Math.max(dif(totIng, 'ing'), dif(totEgr, 'egr'))

    // fecha de hoy (CATALOGO) y movimientos proyectados (BD MOVIMIENTOS)
    let hoy = ''
    const cat = wb.SheetNames.find((n) => /cat(a|á)logo/i.test(n))
    if (cat) {
      for (const row of X.sheetGrid(wb, cat).slice(0, 20)) {
        const k = (row || []).findIndex((c) => /fecha\s+de\s+hoy/i.test(txt(c)))
        if (k >= 0) hoy = toIso((row || []).slice(k + 1).find(esFecha)) || hoy
      }
    }
    const mov = movimientos(wb)
    const reales = sem.filter((s) => s.origen === 'real' && Object.keys(s.cajas).length)
    const ult = reales[reales.length - 1]
    if (!hoy) hoy = ult ? ult.lunes : lunes[0]
    return {
      rows: [...sem, ...lin, ...mov],
      corteSugerido: hoy,
      extra: { uf, hoy, descuadre },
      resumen: `${sem.length} semanas (${F.fecha(lunes[0])} a ${F.fecha(lunes[lunes.length - 1])}) · ${lin.length} conceptos · caja real al ${ult ? F.fecha(ult.lunes) : '–'} · ${mov.length} movimientos proyectados`,
    }
  }

  /** Movimientos en estado Proyectado de la hoja «BD MOVIMIENTOS» (sin los de inmobiliarias). */
  function movimientos(wb) {
    const sn = wb.SheetNames.find((n) => /bd\s*movimientos/i.test(n))
    if (!sn) return []
    const g = X.sheetGrid(wb, sn)
    const want = { f: /^FECHA/, con: /^CONCEPTO/, monto: /^MONTO\$?\(?POSITIVO|^MONTO\$$|^MONTO$/, est: /^ESTADO/, emp: /^EMPRESA/, contra: /^CONTRAPARTE/, doc: /^NDOC|^N.DOC/, det: /^DETALLE/, tipo: /^TIPO$/, grupo: /^GRUPO$/, bloque: /^BLOQUE$/, flujo: /^MONTOFLUJO/ }
    for (let i = 0; i < Math.min(g.length, 20); i++) {
      const row = g[i] || []
      const idx = {}
      row.forEach((c, j) => {
        const h = H(c)
        for (const [k, re] of Object.entries(want)) if (idx[k] == null && re.test(h)) idx[k] = j
      })
      if (idx.f == null || idx.con == null || idx.est == null || (idx.monto == null && idx.flujo == null)) continue
      const out = []
      for (let j = i + 1; j < g.length; j++) {
        const r = g[j] || []
        if (!/proyectad/i.test(txt(r[idx.est]))) continue
        const f = toIso(r[idx.f])
        const con = txt(r[idx.con])
        if (!f || !con) continue
        const bloque = idx.bloque == null ? '' : txt(r[idx.bloque])
        if (/inmobiliari/i.test(bloque)) continue
        const tipo = idx.tipo == null ? '' : txt(r[idx.tipo])
        let m = idx.flujo != null && X.hasValue(r[idx.flujo]) ? num(r[idx.flujo]) : Math.abs(num(r[idx.monto]))
        if (idx.flujo == null || !X.hasValue(r[idx.flujo])) m = /egreso/i.test(tipo) ? -m : m
        const o = (k) => (idx[k] == null ? '' : txt(r[idx[k]]))
        out.push({ t: 'mov', f, con, m, emp: o('emp') === '-' ? '' : o('emp'), contra: o('contra') === '-' ? '' : o('contra'), det: o('det'), grupo: o('grupo'), ffmm: esFFMM(con) })
      }
      return out.sort((a, b) => (a.f < b.f ? -1 : a.f > b.f ? 1 : 0))
    }
    return []
  }

  // ---------- cálculos ----------
  const suma = (a) => a.reduce((s, x) => s + (x || 0), 0)

  /** Agrega las semanas de un mes (cada semana cuenta en el mes de su lunes). */
  function porMes(sem, lin, mes) {
    const ks = []
    sem.forEach((s, k) => s.mes === mes && ks.push(k))
    if (!ks.length) return null
    const val = (r) => suma(ks.map((k) => r.v[k]))
    const ini = sem[ks[0]].ini
    const fin = sem[ks[ks.length - 1]].fin
    const neto = suma(ks.map((k) => sem[k].neto))
    const real = ks.filter((k) => sem[k + 1] ? sem[k + 1].origen === 'real' : false).length
    const estado = real === ks.length ? 'Real' : real ? 'Real + proyectado' : 'Proyectado'
    const ultReal = [...ks].reverse().find((k) => sem[k].ffmm != null || Object.keys(sem[k].cajas).length)
    const cajaFFMM = ultReal == null ? null : suma(Object.values(sem[ultReal].cajas)) + (sem[ultReal].ffmm || 0)
    return { mes, ks, val, ini, fin, neto, ajuste: fin - ini - neto, estado, deuda: sem[ks[ks.length - 1]].deuda, cajaFFMM }
  }

  /** Saldos reales por empresa en una semana: gestoras, inversoras y FFMM. */
  function saldos(s) {
    const emp = Object.entries(s.cajas)
    const gest = emp.filter(([n]) => !esInversora(n))
    const inv = emp.filter(([n]) => esInversora(n))
    const G = suma(gest.map((e) => e[1]))
    const I = suma(inv.map((e) => e[1]))
    const FF = s.ffmm || 0
    return { gest, inv, G, I, FF, T: G + I + FF }
  }

  // ---------- informe ----------
  const lblMes = (m) => F.mesCorto(m).replace(/-20(\d\d)$/, '-$1')
  const lblSem = (l) => l.slice(8, 10) + '/' + l.slice(5, 7)

  function render(data, u) {
    const all = data.rows
    const ex = data.meta.extra || {}
    const sem = U.memo(data, 'sem', () => all.filter((r) => r.t === 'sem'))
    const lin = U.memo(data, 'lin', () => all.filter((r) => r.t === 'lin'))
    const mov = U.memo(data, 'mov', () => all.filter((r) => r.t === 'mov'))
    const meses = U.memo(data, 'meses', () => [...new Set(sem.map((s) => s.mes))])
    const uf = ex.uf || 0
    const hoy = ex.hoy || ''
    const n = [3, 4, 6].includes(+u.n) ? +u.n : 3
    const m0 = hoy.slice(0, 7)
    const m1 = u.m1 && meses.includes(u.m1) ? u.m1 : meses.includes(m0) ? m0 : meses[0]
    const i1 = meses.indexOf(m1)
    const hz = meses.slice(i1, i1 + n)
    const useUF = u.cur === 'uf' && uf > 0
    const cv = (v) => (v == null ? null : useUF ? v / uf : v)
    const fmt = (v) => (v == null ? '–' : useUF ? F.uf(cv(v)) : F.money(v))
    const fmtC = (v) => (v == null ? '–' : useUF ? F.uf(v) : F.money(v)) // ya convertido
    const abbr = (v) => (useUF ? 'UF ' + F.int(v) : '$' + F.int(v / 1e6) + ' MM')
    const sign = (v) => `<span class="${v < -0.5 ? 'ng' : v > 0.5 ? 'pos' : 'vneu'}">${v > 0.5 ? '+' : ''}${fmt(v)}</span>`

    // ---- cajas resumen: último saldo real ----
    const reales = sem.map((s, k) => ({ s, k })).filter(({ s }) => s.origen === 'real' && (Object.keys(s.cajas).length || s.ffmm != null))
    const R = reales[reales.length - 1]
    const Rp = reales[reales.length - 2]
    const Rm = R && reales.find(({ s }) => s.mes === R.s.mes)
    const S = R ? saldos(R.s) : null
    const Sp = Rp ? saldos(Rp.s) : null
    const Sm = Rm && Rm !== R ? saldos(Rm.s) : null
    const box = (title, color, v, vp, vm, list, extra = '') => {
      const max = Math.max(1, ...list.map((e) => Math.abs(e[1])))
      return `<section class="fc-box" style="--fc:${color}"><h3>${title}</h3><b>${fmt(v)}</b><p>${
        vp != null ? `${sign(v - vp)} vs semana anterior` : ''
      }${vm != null ? `<br>${sign(v - vm)} desde inicio de ${F.mesLargo(R.s.mes).split(' ')[0].toLowerCase()}` : ''}</p>${
        list.length
          ? `<ul>${list
              .sort((a, b) => b[1] - a[1])
              .map(([nm, x]) => `<li title="${esc(nm + ': ' + fmt(x))}"><span>${esc(nm)}</span><i><u style="width:${(Math.max(0, x) / max) * 100}%"></u></i><em>${abbr(cv(x))}</em></li>`)
              .join('')}</ul>`
          : ''
      }${extra}</section>`
    }
    const cajas = S
      ? `<div class="fc-boxes">${[
          box('Gestoras', C.gest, S.G, Sp && Sp.G, Sm && Sm.G, S.gest),
          box('Inversoras', C.inv, S.I, Sp && Sp.I, Sm && Sm.I, S.inv),
          box('Fondos mutuos (FFMM)', C.ffmm, S.FF, Sp && Sp.FF, Sm && Sm.FF, [], `<p class="fc-note">${F.pct(S.FF, S.T)} del disponible total</p>`),
          box(
            'Disponible total',
            C.a,
            S.T,
            Sp && Sp.T,
            Sm && Sm.T,
            [
              ['Gestoras', S.G],
              ['Inversoras', S.I],
              ['FFMM', S.FF],
            ],
            useUF ? '' : uf ? `<p class="fc-note">${F.uf(S.T / uf)}</p>` : '',
          ),
        ].join('')}</div>`
      : '<p class="note">El archivo no trae saldos de caja reales por empresa.</p>'

    // ---- meses ----
    const M = hz.map((m) => porMes(sem, lin, m)).filter(Boolean)
    const ksH = M.flatMap((x) => x.ks)
    const opLin = lin.filter((r) => !r.ffmm)
    const sumH = (f) => suma(opLin.filter(f).map((r) => suma(ksH.map((k) => r.v[k]))))
    const ingH = sumH((r) => r.tipo === 'ing')
    const egrH = sumH((r) => r.tipo === 'egr')
    const fijos = /proveedor|remunera|administra|impuesto|patente|contribuci|cr(e|é)dito/i
    const burn = M.length ? -sumH((r) => r.tipo === 'egr' && fijos.test(r.grupo)) / M.length : 0
    const finH = M.length ? M[M.length - 1].fin : 0
    const iniH = M.length ? M[0].ini : 0
    const semH = ksH.map((k) => ({ k, s: sem[k] }))
    const minW = semH.reduce((m, x) => (!m || x.s.fin < m.s.fin ? x : m), null)
    const negs = semH.filter((x) => x.s.fin < 0)
    const deuda0 = M.length ? sem[M[0].ks[0]].deuda : null
    const deuda1 = M.length ? M[M.length - 1].deuda : null
    const devol = -sumH((r) => r.tipo === 'egr' && /devoluci(o|ó)n\s+pr(e|é)stamo/i.test(r.con))
    const ingOp = sumH((r) => r.tipo === 'ing' && /operacional/i.test(r.grupo))
    const disp = S ? S.T : null
    const hzTxt = M.length ? `${lblMes(M[0].mes)} a ${lblMes(M[M.length - 1].mes)}` : ''

    const kpis = U.kpis([
      U.kpi(`Saldo de caja proyectado a fin de ${M.length ? F.mesLargo(M[M.length - 1].mes).toLowerCase() : '–'}`, fmt(finH), `Parte en ${fmt(iniH)} · variación ${sign(finH - iniH)}`, finH < 0 ? 'neg' : ''),
      U.kpi(
        'Punto más bajo de caja',
        minW ? fmt(minW.s.fin) : '–',
        minW ? `Semana ${esc(minW.s.lbl || lblSem(minW.s.lunes))} · ${negs.length ? `<span class="ng">${negs.length} ${negs.length === 1 ? 'semana' : 'semanas'} con saldo negativo</span>` : 'sin semanas negativas'}` : '',
        minW && minW.s.fin < 0 ? 'neg' : '',
      ),
      U.kpi(`Ingresos proyectados (${hzTxt})`, fmt(ingH), `Operacionales ${abbr(cv(ingOp))} · por gestionar ${abbr(cv(ingH - ingOp))} · sin rescates de FFMM`),
      U.kpi(`Egresos proyectados (${hzTxt})`, fmt(-egrH), `Promedio ${fmt(-egrH / (M.length || 1))} al mes · sin inversión en FFMM`),
      U.kpi('Gasto fijo mensual', fmt(burn), disp != null && burn > 0 ? `Caja + FFMM cubre <b>${F.dec2(disp / burn).replace(/,00$/, '')} meses</b> de gasto fijo` : 'Proveedores, remuneraciones, administración, impuestos, patentes y créditos'),
      U.kpi('Deuda con inversionistas', fmt(deuda1 == null ? null : -deuda1), deuda0 != null ? `Devoluciones en el período ${fmt(devol)} · al inicio ${fmt(-deuda0)}` : ''),
    ])

    // ---- gráfico 1: caja semanal real y proyectada ----
    const kEnd = ksH.length ? ksH[ksH.length - 1] : sem.length - 1
    const kR = R ? R.k : -1
    const W = sem.slice(0, kEnd + 1)
    // un punto por lunes (saldo al inicio de la semana) y uno final con el saldo al cierre del horizonte
    const finW = W.length ? W[W.length - 1] : null
    const sig = finW ? new Date(Date.parse(finW.lunes + 'T00:00:00Z') + 7 * 864e5).toISOString().slice(0, 10) : ''
    const g1 = Charts.lines({
      labels: [...W.map((s) => lblSem(s.lunes)), ...(finW ? [lblSem(sig)] : [])],
      series: [
        { name: 'Caja + FFMM (real)', color: C.ffmm, values: [...W.map((s, k) => (k <= kR && (Object.keys(s.cajas).length || s.ffmm != null) ? cv(suma(Object.values(s.cajas)) + (s.ffmm || 0)) : null)), null] },
        { name: 'Saldo de caja real', color: C.a, values: [...W.map((s, k) => (k <= kR ? cv(s.ini) : null)), null] },
        { name: 'Saldo de caja proyectado', color: C.inv, values: [...W.map((s, k) => (k >= kR ? cv(s.ini) : null)), finW ? cv(finW.fin) : null] },
      ],
      fmt: fmtC,
      axisFmt: (v) => (useUF ? F.int(v) : F.int(v / 1e6)),
      width: 1100,
      height: 270,
      label: 'Saldo de caja semanal real y proyectado',
    })

    // ---- gráfico 2: ingresos y egresos por mes ----
    const iniM = Math.max(0, i1 - 3)
    const MM = meses
      .slice(iniM, i1 + n)
      .map((m) => porMes(sem, lin, m))
      .filter(Boolean)
    const opM = (x, tipo) => suma(opLin.filter((r) => r.tipo === tipo).map(x.val))
    const g2 = Charts.columns({
      labels: MM.map((x) => lblMes(x.mes) + (x.estado === 'Proyectado' ? ' (p)' : '')),
      series: [
        { name: 'Ingresos', color: C.ing, values: MM.map((x) => cv(opM(x, 'ing'))) },
        { name: 'Egresos', color: C.egr, values: MM.map((x) => cv(opM(x, 'egr'))) },
      ],
      fmt: fmtC,
      axisFmt: (v) => (useUF ? F.int(v) : F.int(v / 1e6)),
      width: 540,
      height: 260,
      showLast: false,
      label: 'Ingresos y egresos por mes',
    })
    const g2b = Charts.lines({
      labels: MM.map((x) => lblMes(x.mes)),
      series: [{ name: 'Saldo final del mes', color: C.a, values: MM.map((x) => cv(x.fin)) }],
      fmt: fmtC,
      axisFmt: (v) => (useUF ? F.int(v) : F.int(v / 1e6)),
      width: 540,
      height: 260,
      label: 'Saldo final de caja por mes',
    })

    // ---- barras: egresos por grupo e ingresos por fuente ----
    const barras = (items, color) => {
      const max = Math.max(1, ...items.map((x) => x.v))
      const tot = suma(items.map((x) => x.v))
      return items.length
        ? `<div class="vt-fun fc-fun">${items
            .map(
              (x) =>
                `<div class="vt-frow" title="${esc(x.name + ': ' + fmt(x.v))}"><span>${esc(x.name)}</span><div class="vt-fbar"><i style="width:${(x.v / max) * 100}%;background:${color}"></i></div><b>${abbr(cv(x.v))}</b><small>${F.pct(x.v, tot)}</small></div>`,
            )
            .join('')}</div>`
        : '<p class="note">Sin movimientos en el período.</p>'
    }
    const porGrupo = new Map()
    for (const r of opLin.filter((r) => r.tipo === 'egr')) porGrupo.set(r.grupo, (porGrupo.get(r.grupo) || 0) - suma(ksH.map((k) => r.v[k])))
    const egrG = [...porGrupo].map(([name, v]) => ({ name, v })).filter((x) => x.v > 0.5).sort((a, b) => b.v - a.v)
    const ingF = opLin
      .filter((r) => r.tipo === 'ing')
      .map((r) => ({ name: r.con, v: suma(ksH.map((k) => r.v[k])) }))
      .filter((x) => x.v > 0.5)
      .sort((a, b) => b.v - a.v)

    // ---- saldos reales por empresa (semanas con caja real) ----
    const RS = reales.slice(-12)
    const g5 = RS.length
      ? Charts.columns({
          labels: RS.map(({ s }) => lblSem(s.lunes)),
          series: [
            { name: 'Gestoras', color: C.gest, values: RS.map(({ s }) => cv(saldos(s).G)) },
            { name: 'Inversoras', color: C.inv, values: RS.map(({ s }) => cv(saldos(s).I)) },
            { name: 'FFMM', color: C.ffmm, values: RS.map(({ s }) => cv(saldos(s).FF)) },
          ],
          stacked: true,
          fmt: fmtC,
          axisFmt: (v) => (useUF ? F.int(v) : F.int(v / 1e6)),
          width: 540,
          height: 260,
          showLast: false,
          label: 'Saldos reales por grupo',
        })
      : ''
    const WD = sem.slice(0, kEnd + 1).filter((s) => s.deuda != null)
    const g6 = WD.length
      ? Charts.lines({
          labels: WD.map((s) => lblSem(s.lunes)),
          series: [{ name: 'Saldo deuda', color: C.egr, values: WD.map((s) => cv(-s.deuda)) }],
          fmt: fmtC,
          axisFmt: (v) => (useUF ? F.int(v) : F.int(v / 1e6)),
          min: 0,
          width: 540,
          height: 260,
          label: 'Saldo de la deuda con inversionistas',
        })
      : ''

    // ---- tabla: flujo mensual ----
    const TM = [MM.find((x) => x.mes === meses[i1 - 1]), ...M].filter(Boolean)
    const vis = (r) => TM.some((x) => Math.abs(x.val(r)) > 0.5)
    const cell = (v, b) => `<td class="n${v < -0.5 ? ' ng' : ''}">${b ? '<b>' : ''}${Math.abs(v) < 0.5 ? '–' : fmt(v)}${b ? '</b>' : ''}</td>`
    const fila = (lbl, get, cls = '', b = false) => `<tr class="${cls}"><td>${lbl}</td>${TM.map((x) => cell(get(x), b)).join('')}</tr>`
    const bloque = (tipo) => {
      const ls = lin.filter((r) => r.tipo === tipo)
      const grupos = [...new Set(ls.map((r) => r.grupo))]
      return grupos
        .map((gr) => {
          const gl = ls.filter((r) => r.grupo === gr)
          const sub = (x) => suma(gl.map(x.val))
          return fila(esc(gr), sub, 'grp', true) + gl.filter(vis).map((r) => fila(`<span class="fc-in">${esc(r.con)}${r.ffmm ? ' <small>(informativo)</small>' : ''}</span>`, (x) => x.val(r), 'fc-l')).join('')
        })
        .join('')
    }
    const tot = (tipo) => (x) => suma(lin.filter((r) => r.tipo === tipo).map(x.val))
    const tabla = `<div class="scroll"><table class="fc-tb" style="min-width:${300 + TM.length * 150}px"><thead><tr><th>Concepto</th>${TM.map(
      (x) => `<th class="n">${F.mesLargo(x.mes)}<small>${x.estado}</small></th>`,
    ).join('')}</tr></thead><tbody>${fila('Saldo inicial del mes', (x) => x.ini, 'tot', true)}<tr class="hd"><td colspan="${TM.length + 1}">Ingresos</td></tr>${bloque('ing')}${fila(
      'Total ingresos',
      tot('ing'),
      'tot',
      true,
    )}<tr class="hd"><td colspan="${TM.length + 1}">Egresos</td></tr>${bloque('egr')}${fila('Total egresos', tot('egr'), 'tot', true)}${fila('Flujo neto del mes', (x) => x.neto, 'tot', true)}${
      TM.some((x) => Math.abs(x.ajuste) > 0.5) ? fila('Ajuste por caja real cargada', (x) => x.ajuste) : ''
    }${fila('Saldo final del mes', (x) => x.fin, 'fin', true)}${fila('Saldo final caja + FFMM (real)', (x) => x.cajaFFMM ?? 0)}</tbody></table></div>`

    // ---- próximos pagos y cobros ----
    const hasta = (() => {
      const d = new Date(hoy + 'T00:00:00Z')
      d.setUTCDate(d.getUTCDate() + 28)
      return d.toISOString().slice(0, 10)
    })()
    const prox = mov.filter((m) => !m.ffmm && m.f <= hasta)
    const atr = prox.filter((m) => m.f < hoy)
    const pIng = suma(prox.filter((m) => m.m > 0).map((m) => m.m))
    const pEgr = suma(prox.filter((m) => m.m < 0).map((m) => m.m))
    const t8 = prox.length
      ? `<div class="tbox fc-prox"><table style="min-width:960px"><thead><tr><th>Fecha</th><th>Concepto</th><th>Empresa</th><th>Contraparte</th><th>Detalle</th><th class="n">Cobro</th><th class="n">Pago</th></tr></thead><tbody>${prox
          .map(
            (m) =>
              `<tr${m.f < hoy ? ' class="fc-atr"' : ''}><td>${F.fecha(m.f)}${m.f < hoy ? ' <span class="pill fc-pill">Atrasado</span>' : ''}</td><td>${esc(m.con)}</td><td>${esc(m.emp)}</td><td>${esc(m.contra)}</td><td class="fc-det" title="${esc(m.det)}">${esc(m.det)}</td><td class="n">${
                m.m > 0 ? fmt(m.m) : ''
              }</td><td class="n">${m.m < 0 ? `<span class="ng">${fmt(m.m)}</span>` : ''}</td></tr>`,
          )
          .join('')}</tbody><tfoot><tr><td colspan="5">Totales (${prox.length} movimientos)</td><td class="n">${fmt(pIng)}</td><td class="n ng">${fmt(pEgr)}</td></tr></tfoot></table></div>`
      : '<p class="note">No hay movimientos proyectados en las próximas 4 semanas.</p>'

    const mesOpts = meses.map((m) => [m, F.mesLargo(m)])
    const ctx = `Caja real al <b>${R ? F.fecha(R.s.lunes) : '–'}</b> · fecha del flujo ${F.fecha(hoy)} · UF del día $${F.dec2(uf)} · proyección ${hzTxt}${
      ex.descuadre > 1 ? ' · <span class="ng">los conceptos no cuadran con los totales de la hoja</span>' : ''
    }`

    return `<div class="wrap">
      ${U.bar([
        U.field('Mes inicial', U.select('m1', m1, mesOpts, { all: null }), '0 1 200px'),
        U.field('Horizonte', U.seg('n', String(n), [['3', '3 meses'], ['4', '4 meses'], ['6', '6 meses']], 'Horizonte')),
        U.field('Moneda', U.seg('cur', useUF ? 'uf' : 'clp', [['clp', '$'], ['uf', 'UF']], 'Moneda')),
      ])}
      <p class="ctx">${ctx}</p>
      ${cajas}
      <div class="fc-k3">${kpis}</div>
      ${U.card(
        { title: 'Caja semanal: real y proyectada', sub: `Saldo de cada lunes; el último punto es el saldo al cierre del horizonte · ${useUF ? 'UF' : 'millones de $'}` },
        g1 +
          Charts.legend([
            { name: 'Saldo de caja real', color: C.a, line: true },
            { name: 'Saldo de caja proyectado', color: C.inv, line: true },
            { name: 'Caja + FFMM (real)', color: C.ffmm, line: true },
          ]) +
          (negs.length ? `<p class="note"><span class="ng">Atención:</span> la proyección queda negativa en ${negs.map((x) => esc(x.s.lbl || lblSem(x.s.lunes))).join(', ')}.</p>` : ''),
      )}
      <div class="two">
        ${U.card({ title: 'Ingresos y egresos por mes', sub: `Sin movimientos de FFMM · (p) = proyectado · ${useUF ? 'UF' : 'millones de $'}` }, g2 + Charts.legend([{ name: 'Ingresos', color: C.ing }, { name: 'Egresos', color: C.egr }]))}
        ${U.card({ title: 'Saldo de caja al cierre de cada mes', sub: `Real y proyectado · ${useUF ? 'UF' : 'millones de $'}` }, g2b)}
      </div>
      <div class="two">
        ${U.card({ title: `¿En qué se va la caja? (${hzTxt})`, sub: 'Egresos proyectados por grupo' }, barras(egrG, C.egr))}
        ${U.card({ title: `¿De dónde viene la caja? (${hzTxt})`, sub: 'Ingresos proyectados por fuente' }, barras(ingF, C.ing))}
      </div>
      <div class="two">
        ${U.card({ title: 'Saldos reales por grupo', sub: `Últimas ${RS.length} semanas con caja real · ${useUF ? 'UF' : 'millones de $'}` }, g5 + Charts.legend([{ name: 'Gestoras', color: C.gest }, { name: 'Inversoras', color: C.inv }, { name: 'FFMM', color: C.ffmm }]))}
        ${U.card({ title: 'Deuda con inversionistas', sub: `Saldo semanal según el plan de devoluciones · ${useUF ? 'UF' : 'millones de $'}` }, g6)}
      </div>
      ${U.card({ title: 'Flujo mensual', sub: 'Mes anterior y meses del horizonte · los conceptos en cero se ocultan' }, tabla)}
      ${U.card(
        { title: 'Próximos pagos y cobros', sub: `Movimientos proyectados hasta el ${F.fecha(hasta)}${atr.length ? ` · <span class="ng">${atr.length} atrasados</span>` : ''}` },
        t8,
      )}
    </div>`
  }

  MDA.registerModule({
    id: 'flujo',
    label: 'Flujo de Caja',
    section: 'FINANZAS',
    hint: 'Sube el Excel del Flujo de Caja (Flujo_Final_dd.mm.aaaa.xlsx). Se lee la hoja «FLUJO SEMANAL 52S» (gestoras e inversoras), los movimientos proyectados de «BD MOVIMIENTOS» y la fecha de «CATALOGO». Cada archivo reemplaza al anterior.',
    upload: 'single',
    corteDelArchivo: true,
    parse,
    extraMeta: (rows, parsed) => (parsed[0] && parsed[0].extra) || {},
    stamp(meta) {
      const h = (meta.extra && meta.extra.hoy) || meta.corte
      return { ok: true, html: `Flujo al <b>${F.fecha(h)}</b> · cargado ${F.fechaHora(meta.cargado)}` }
    },
    report: { init: () => ({ m1: '', n: '3', cur: 'clp' }), render },
    calc: { porMes, saldos, movimientos },
  })
})((window.MDA = window.MDA || {}))
