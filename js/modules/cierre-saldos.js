/*
 * Tesorería › Cierre de Saldos: Informe de Cierre de Saldos mensual (histórico acumulativo).
 * Hoja «Saldo Mensual CtasCtes» (antes «Cierre Mensual Saldos»): bloques Bancos Inversoras,
 * Gestoras e Inmobiliarias (cuentas corrientes) y Fondos Mutuos (FFMM, saldo según cartola).
 * La hoja «Cartolas FFMM» aporta inversiones, rescates y rentabilidad de cada mes.
 */
;(function (MDA) {
  const { X, F, U } = MDA
  const { esc } = U
  const { txt, num, toIso } = X

  // ---------- lectura ----------
  /** Banco normalizado: sin sufijos “1”, “2”, “USD”; Itau → Itaú; Banco Chile → Banco de Chile. */
  function bancoNormalizado(ent) {
    let x = txt(ent)
    for (let i = 0; i < 3; i++) x = x.replace(/\s+(USD|\d+)$/i, '').trim()
    if (/ita[uú]/i.test(x)) x = 'Banco Itaú'
    if (/^(banco\s+)?chile$/i.test(x)) x = 'Banco de Chile'
    if (/^bco\.?\s+/i.test(x)) x = x.replace(/^bco\.?\s+/i, 'Banco ')
    return x
  }
  const accountKey = (r) => r.rut + '|' + r.ent + '|' + r.cta

  const ymOf = (v) => {
    if (typeof v === 'number') return v > 30000 && v < 80000 && Number.isInteger(v) ? toIso(v).slice(0, 7) : ''
    if (v instanceof Date) return toIso(v).slice(0, 7)
    return /^\d{1,2}[-/.]\d{1,2}[-/.]\d{4}$|^\d{4}-\d{2}-\d{2}/.test(txt(v)) ? toIso(v).slice(0, 7) : ''
  }

  /** Título de sección: una sola celda con texto “Bancos …” o “Fondos Mutuos” (no una fila de datos como “Banco Santander 1”). */
  function sectionTitle(cells) {
    const filled = cells.filter(Boolean)
    if (filled.length !== 1) return null
    const t = filled[0]
    if (/^fondos?\s+mutuos?$/i.test(t)) return FFMM
    if (!/^bancos\s/i.test(t) && !/gestora|inmobiliaria|inversora/i.test(t)) return null
    if (/\s(\d+|usd)$/i.test(t)) return null
    return /inversora/i.test(t) ? 'Inversora' : /gestora/i.test(t) ? 'Gestora' : /inmobiliaria/i.test(t) ? 'Inmobiliaria' : t.replace(/^bancos?\s+/i, '')
  }
  const FFMM = '\u0000FFMM'
  /** Tipo de saldo: cuenta corriente (por defecto, también en bases antiguas) o fondo mutuo. */
  const tipoOf = (r) => r.tipo || 'cc'
  const TIPO_LBL = { cc: 'Cuenta corriente', ffmm: 'Fondo mutuo' }
  /** Grupo de una empresa que no tiene cuenta corriente (solo fondo mutuo), por su nombre. */
  const grupoPorNombre = (emp) => (/inmobiliaria|^mar\s/i.test(emp) ? 'Inmobiliaria' : /inversi(o|ó)n/i.test(emp) ? 'Inversora' : 'Gestora')
  const GORDER = ['Inversora', 'Gestora', 'Inmobiliaria']
  const ordenGrupos = (gs) => [...gs].sort((a, b) => (GORDER.indexOf(a) + 1 || 99) - (GORDER.indexOf(b) + 1 || 99) || a.localeCompare(b, 'es'))
  /** Tipo de fondo (Money Market, Renta Corto Plazo…) desde «FONDO - SERIE». */
  const fondoDe = (cta) => titulo(String(cta || '').split(/\s+-\s+/)[0] || 'Fondo')
  const titulo = (s) => X.txt(s).toLowerCase().replace(/(^|\s)(\p{L})/gu, (m, a, b) => a + b.toUpperCase())

  /** Hoja «Cartolas FFMM», tabla de saldos mensuales: saldo inicial, inversiones, rescates, rentabilidad y saldo final. */
  function cartolas(wb) {
    const sn = wb.SheetNames.find((n) => /cartola/i.test(n))
    if (!sn) return []
    const g = X.sheetGrid(wb, sn)
    const H = (v) => X.looseHeader(v)
    const want = { rut: 'RUT', emp: 'EMPRESA', adm: 'ADMINISTRADORA', fondo: 'FONDOMUTUO', serie: 'SERIE', mes: 'MES', ini: 'SALDOINICIAL', inv: 'INVERSIONES', resc: 'RESCATES', rent: 'RENTABILIDAD', fin: 'SALDOFINAL' }
    const out = []
    for (let i = 0; i < g.length; i++) {
      const row = g[i] || []
      const idx = {}
      row.forEach((c, j) => {
        const h = H(c)
        for (const [k, w] of Object.entries(want)) if (idx[k] == null && h && (h === w || h.startsWith(w))) idx[k] = j
      })
      if (['rut', 'emp', 'fondo', 'mes', 'inv', 'resc', 'rent', 'fin'].some((k) => idx[k] == null)) continue
      for (let j = i + 1; j < g.length; j++) {
        const r = g[j] || []
        const rut = txt(r[idx.rut])
        if (!rut || !/\d/.test(rut)) break
        const mes = ymOf(r[idx.mes])
        if (!mes) continue
        const n = (k) => (idx[k] == null ? 0 : num(r[idx[k]]))
        out.push({ mes, rut, emp: txt(r[idx.emp]).toUpperCase(), adm: idx.adm == null ? '' : txt(r[idx.adm]), fondo: txt(r[idx.fondo]), serie: idx.serie == null ? '' : txt(r[idx.serie]), ini: n('ini'), inv: n('inv'), resc: n('resc'), rent: n('rent'), fin: n('fin') })
      }
      break
    }
    return out
  }

  /** Serie diaria (fecha, valor) de una hoja; toma el último valor de cada mes. */
  function cierrePorMes(grid) {
    const pts = []
    for (const r of grid) {
      if (!r) continue
      const i = r.findIndex((x) => (typeof x === 'number' && Number.isInteger(x) && x > 30000 && x < 80000) || (typeof x === 'string' && /^\d{1,2}[-/.]\d{1,2}[-/.]\d{4}$/.test(x.trim())))
      if (i < 0) continue
      const d = toIso(r[i])
      const v = r.slice(i + 1).find((x) => typeof x === 'number' || (typeof x === 'string' && /\d/.test(x)))
      const n = v == null ? 0 : num(v)
      if (d && n > 0) pts.push([d, n])
    }
    pts.sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0))
    const out = new Map()
    for (const [d, v] of pts) out.set(d.slice(0, 7), v)
    return out
  }

  function parse(wb, fileName = '') {
    const sn =
      wb.SheetNames.find((n) => /saldo\s*mensual\s*ctas/i.test(n)) ||
      wb.SheetNames.find((n) => /cierre\s*mensual\s*saldos/i.test(n)) ||
      wb.SheetNames.find((n) => /cierre\s*mensual|saldo\s*mensual/i.test(n))
    if (!sn) throw new X.ParseError((fileName ? fileName + ': ' : '') + 'no se encontró la hoja “Saldo Mensual CtasCtes” (o “Cierre Mensual Saldos”).')
    const grid = X.sheetGrid(wb, sn)
    const rows = []
    let grp = ''
    let hdr = null
    for (const r of grid) {
      if (!r) continue
      const cells = r.map((x) => txt(x))
      const title = sectionTitle(cells)
      if (title) {
        grp = title
        hdr = null
        continue
      }
      const up = cells.map((x) => x.toUpperCase())
      const iR = up.indexOf('RUT')
      if (iR >= 0 && up.includes('EMPRESA')) {
        const months = []
        r.forEach((x, i) => {
          const m = ymOf(x)
          if (m) months.push([i, m])
        })
        hdr = { rut: iR, emp: up.indexOf('EMPRESA'), ent: up.findIndex((x) => x.startsWith('ENTIDAD')), cta: up.findIndex((x) => x.startsWith('CUENTA') || x.startsWith('FONDO')), months }
        continue
      }
      if (!hdr) continue
      const rut = cells[hdr.rut]
      if (!rut || !/\d/.test(rut)) {
        if (/^totales?$/i.test(cells.find(Boolean) || '')) hdr = null
        continue
      }
      const ent = hdr.ent >= 0 ? cells[hdr.ent] : ''
      for (const [i, mes] of hdr.months) {
        const v = r[i]
        // celda vacía = la cuenta no existía ese mes (no es cero)
        if (v == null || (typeof v === 'string' && (!v.trim() || v.trim() === '-'))) continue
        rows.push({
          mes,
          tipo: grp === FFMM ? 'ffmm' : 'cc',
          g: grp === FFMM ? '' : grp || 'Sin grupo',
          rut,
          emp: cells[hdr.emp].toUpperCase(),
          ent,
          ban: bancoNormalizado(ent),
          cta: (hdr.cta >= 0 ? cells[hdr.cta] : '') || 'Sin N°',
          saldo: num(v),
        })
      }
    }
    if (!rows.length) throw new X.ParseError((fileName ? fileName + ': ' : '') + 'la hoja de cierre no tiene saldos.')
    // grupo por empresa: el primer bloque donde aparece (MKF Inversiones va completa en Inversoras,
    // aunque su cuenta BCI esté en el bloque de Gestoras); los fondos mutuos toman el grupo de su empresa
    const gDe = new Map()
    for (const r of rows) if (r.tipo === 'cc' && !gDe.has(r.rut)) gDe.set(r.rut, r.g)
    for (const r of rows) r.g = gDe.get(r.rut) || (r.tipo === 'ffmm' ? grupoPorNombre(r.emp) : r.g)
    const fc = rows.reduce((x, r) => (r.mes > x ? r.mes : x), '')
    const meses = F.uniq(rows.map((r) => r.mes))
    // UF (diaria) y dólar observado (días hábiles): último valor de cada mes
    const ufS = wb.SheetNames.find((n) => /^\s*uf\s*$/i.test(n))
    const usS = wb.SheetNames.find((n) => /d[oó]lar/i.test(n))
    const ufM = ufS ? cierrePorMes(X.sheetGrid(wb, ufS)) : new Map()
    const usM = usS ? cierrePorMes(X.sheetGrid(wb, usS)) : new Map()
    const ind = {}
    for (const m of meses) if (ufM.has(m) || usM.has(m)) ind[m] = { uf: ufM.get(m) ?? null, usd: usM.get(m) ?? null }
    const nCtas = new Set(rows.filter((r) => r.mes === fc && r.tipo === 'cc').map(accountKey)).size
    const ff = rows.filter((r) => r.mes === fc && r.tipo === 'ffmm')
    const cart = cartolas(wb)
    return {
      rows: rows.map((r) => ({ ...r, fc })),
      ind,
      fc,
      corteSugerido: fc,
      extra: { ind, cart },
      resumen: `${meses.length} meses (${F.mesCorto(meses[0])} a ${F.mesCorto(fc)}) · ${nCtas} cuentas corrientes${
        ff.length ? ` y ${ff.length} fondos mutuos (${F.money(ff.reduce((s, r) => s + r.saldo, 0))})` : ' · sin fondos mutuos en el archivo'
      } al cierre de ${F.mesLargo(fc)}`,
    }
  }

  /**
   * Histórico acumulativo. Clave = RUT + entidad + cuenta + mes. Si un mes ya existe, prevalece
   * el archivo cuyo último mes es más reciente (a igualdad, el que se está cargando): ese mes se
   * toma completo desde ese archivo.
   */
  function mergeHistorico(old, add) {
    const all = [...old.map((r) => ({ r, nuevo: false })), ...add.map((r) => ({ r, nuevo: true }))]
    const win = new Map()
    for (const { r, nuevo } of all) {
      const w = win.get(r.mes)
      if (!w || r.fc > w.fc || (r.fc === w.fc && nuevo && !w.nuevo)) win.set(r.mes, { fc: r.fc, nuevo })
    }
    const seen = new Set()
    const out = []
    for (const { r, nuevo } of all) {
      const w = win.get(r.mes)
      if (r.fc !== w.fc || nuevo !== w.nuevo) continue
      const k = accountKey(r) + '|' + r.mes
      if (seen.has(k)) continue
      seen.add(k)
      out.push(r)
    }
    return out.sort((a, b) => (a.mes < b.mes ? -1 : a.mes > b.mes ? 1 : 0))
  }

  // ---------- cálculos ----------
  const conv = (v, mes, cur, ind) => {
    if (cur === 'clp') return v
    const d = ind[mes] && ind[mes][cur]
    return d ? v / d : null
  }
  const sumMes = (rows, mes, f = () => true) => rows.reduce((s, r) => (r.mes === mes && f(r) ? s + r.saldo : s), 0)
  function mesAnterior(meses, mes) {
    const i = meses.indexOf(mes)
    return i > 0 ? meses[i - 1] : ''
  }
  const mismoMesAnoAnterior = (mes) => +mes.slice(0, 4) - 1 + mes.slice(4)

  /** Saldo por empresa en el mes elegido (a) y el de comparación (b). */
  function porEmpresa(rows, mes, cmp) {
    const E = new Map()
    for (const r of rows) {
      if (r.mes !== mes && r.mes !== cmp) continue
      const k = r.rut + '|' + r.emp
      let e = E.get(k)
      if (!e) E.set(k, (e = { k, rut: r.rut, emp: r.emp, g: r.g, n: 0, a: 0, b: 0, f: 0 }))
      if (r.mes === mes) {
        e.a += r.saldo
        e.n++
        if (tipoOf(r) === 'ffmm') e.f += r.saldo
      } else e.b += r.saldo
    }
    return [...E.values()]
  }

  /** Cuentas con el mismo saldo en los últimos 3 meses hasta `mes`, y cuántos meses seguidos llevan así. */
  function sinMovimiento(rows, meses, mes) {
    const i = meses.indexOf(mes)
    if (i < 2) return []
    const idx = new Map()
    for (const r of rows) idx.set(accountKey(r) + '|' + r.mes, r)
    const out = []
    for (const r of rows) {
      if (r.mes !== mes || tipoOf(r) !== 'cc') continue
      let n = 0
      for (let j = i; j >= 0; j--) {
        const x = idx.get(accountKey(r) + '|' + meses[j])
        if (x && x.saldo === r.saldo) n++
        else break
      }
      if (n >= 3) out.push({ r, n })
    }
    return out.sort((a, b) => b.n - a.n || Math.abs(b.r.saldo) - Math.abs(a.r.saldo))
  }

  // ---------- informe ----------
  const GC = { Gestora: 'var(--gest)', Inmobiliaria: 'var(--acc)', Inversora: 'var(--ap-reclas, #e39b4f)' }
  const FC = ['var(--bi-a, #4f7bc7)', 'var(--bi-b, #0f8a6c)', 'var(--ap-reclas, #e39b4f)', 'var(--bi-neg, #c2410c)']
  const gColor = (g, i) => GC[g] || ['#E39B4F', '#16A34A'][i % 2]

  /** Rango del gráfico de evolución: por defecto los últimos 12 meses. */
  function rango(meses, u) {
    const r1 = u.d1 && meses.includes(u.d1) ? u.d1 : meses[Math.max(0, meses.length - 12)]
    const r2 = u.d2 && meses.includes(u.d2) ? u.d2 : meses[meses.length - 1]
    return [r1, r2]
  }

  /** Fondos mutuos: saldo por fondo, movimientos y rentabilidad (cartolas), detalle del mes. */
  function ffmmSection({ data, rowsT, rng, mes, cmp, cv, fmt, abbr, u }) {
    const ff = rowsT.filter((r) => tipoOf(r) === 'ffmm')
    const desde = ff.reduce((m, r) => (!m || r.mes < m ? r.mes : m), '')
    const meses = rng.filter((m) => m >= desde)
    const fondos = F.uniq(ff.map((r) => fondoDe(r.cta))).sort((a, b) => sumMes(ff, mes, (r) => fondoDe(r.cta) === b) - sumMes(ff, mes, (r) => fondoDe(r.cta) === a))
    const colF = (f) => FC[fondos.indexOf(f)] || 'var(--bi-ctx, #dbe3ef)'
    const lbl = (m) => F.mesCorto(m).replace(/-20(\d\d)$/, '-$1')
    const g1 = U.card(
      { title: 'Fondos mutuos: saldo al cierre de cada mes', sub: 'Según cartola · por tipo de fondo' },
      meses.length
        ? MDA.Charts.columns({
            labels: meses.map(lbl),
            series: fondos.map((f) => ({ name: f, color: colF(f), values: meses.map((m) => cv(sumMes(ff, m, (r) => fondoDe(r.cta) === f), m) || 0) })),
            stacked: true,
            fmt,
            axisFmt: (v) => abbr(v).replace(/^\$/, '$ '),
            width: 540,
            height: 250,
            label: 'Saldo en fondos mutuos por mes',
          }) + MDA.Charts.legend(fondos.map((f) => ({ name: f, color: colF(f) })))
        : '<p class="note">Sin saldos de fondos mutuos en el rango elegido.</p>',
    )
    // movimientos según cartolas (respetan los filtros de grupo, empresa y administradora)
    const ruts = new Set(ff.map((r) => r.rut)) // empresas con fondos, ya filtradas por grupo, empresa y administradora
    const cart = ((data.meta.extra && data.meta.extra.cart) || []).filter((c) => ruts.has(c.rut) && (!u.ban || bancoNormalizado(c.adm) === u.ban))
    const cm = meses.filter((m) => cart.some((c) => c.mes === m))
    const sumC = (m, k) => cart.reduce((s, c) => (c.mes === m ? s + (c[k] || 0) : s), 0)
    const g2 = U.card(
      { title: 'Fondos mutuos: movimientos y rentabilidad', sub: 'Por mes, según cartolas · rescates en negativo' },
      cm.length
        ? MDA.Charts.columns({
            labels: cm.map(lbl),
            series: [
              { name: 'Inversiones', color: 'var(--bi-a, #4f7bc7)', values: cm.map((m) => cv(sumC(m, 'inv'), m) || 0) },
              { name: 'Rescates', color: 'var(--bi-neg, #c2410c)', values: cm.map((m) => -(cv(sumC(m, 'resc'), m) || 0)) },
              { name: 'Rentabilidad', color: 'var(--bi-b, #0f8a6c)', values: cm.map((m) => cv(sumC(m, 'rent'), m) || 0) },
            ],
            fmt,
            axisFmt: (v) => abbr(v).replace(/^\$/, '$ '),
            width: 540,
            height: 250,
            showLast: false,
            label: 'Movimientos de fondos mutuos por mes',
          }) +
          MDA.Charts.legend([
            { name: 'Inversiones', color: 'var(--bi-a, #4f7bc7)' },
            { name: 'Rescates', color: 'var(--bi-neg, #c2410c)' },
            { name: 'Rentabilidad', color: 'var(--bi-b, #0f8a6c)' },
          ]) +
          `<p class="note">Rentabilidad del período ${F.mesCorto(cm[0])} a ${F.mesCorto(cm[cm.length - 1])}: <b>${fmt(cm.reduce((s, m) => s + (cv(sumC(m, 'rent'), m) || 0), 0))}</b>.</p>`
        : '<p class="note">El archivo no trae la hoja «Cartolas FFMM» para estos meses.</p>',
    )
    // detalle del mes por empresa y fondo
    const det = ff.filter((r) => r.mes === mes)
    const cMes = cart.filter((c) => c.mes === mes)
    const findC = (r) => cMes.filter((c) => c.rut === r.rut && F.fold(r.cta).startsWith(F.fold(c.fondo)) && (!c.serie || F.fold(r.cta).includes(F.fold(c.serie))))
    const pb = cmp ? new Map(ff.filter((r) => r.mes === cmp).map((r) => [accountKey(r), r.saldo])) : null
    const tot = { a: 0, inv: 0, resc: 0, rent: 0, b: 0 }
    const filas = det
      .sort((x, y) => y.saldo - x.saldo)
      .map((r) => {
        const cs = findC(r)
        const inv = cs.reduce((s, c) => s + c.inv, 0)
        const resc = cs.reduce((s, c) => s + c.resc, 0)
        const rent = cs.reduce((s, c) => s + c.rent, 0)
        const ini = cs.reduce((s, c) => s + c.ini, 0)
        const b = pb ? pb.get(accountKey(r)) : null
        tot.a += r.saldo
        tot.inv += inv
        tot.resc += resc
        tot.rent += rent
        tot.b += b || 0
        const base = ini + inv
        return U.goRow(
          { rut: r.rut, m1: cmp || mes, m2: mes },
          `<td><span class="pill">${esc(r.g)}</span></td><td>${esc(r.emp)}</td><td>${esc(r.cta)}<br><small class="mute">${esc(r.ent)}</small></td><td class="n">${cmp ? (b == null ? '–' : fmt(cv(b, cmp))) : '–'}</td><td class="n">${
            cs.length ? fmt(cv(inv, mes)) : '–'
          }</td><td class="n">${cs.length ? fmt(cv(-resc, mes)) : '–'}</td><td class="n">${cs.length ? fmt(cv(rent, mes)) : '–'}</td><td class="n"><b>${fmt(cv(r.saldo, mes))}</b></td><td class="n">${
            cs.length && base > 0 ? ((rent / base) * 100).toLocaleString('es-CL', { maximumFractionDigits: 2 }) + ' %' : '–'
          }</td>`,
        )
      })
      .join('')
    const t3 = U.card(
      { title: `Fondos mutuos al cierre de ${F.mesLargo(mes)}`, sub: 'Por empresa y fondo · movimientos del mes según cartola · clic para ver en la base' },
      `<div class="scroll"><table class="cmp2" style="min-width:1100px"><thead><tr><th>Grupo</th><th>Empresa</th><th>Fondo - serie</th><th class="n">Saldo ${cmp ? F.mesCorto(cmp) : 'anterior'}</th><th class="n">Inversiones</th><th class="n">Rescates</th><th class="n">Rentabilidad</th><th class="n">Saldo ${F.mesCorto(
        mes,
      )}</th><th class="n">Rent. del mes</th></tr></thead><tbody>${filas || U.emptyRow(9, 'Sin fondos mutuos en este mes')}</tbody><tfoot><tr><td colspan="3">Totales</td><td class="n">${cmp ? fmt(cv(tot.b, cmp)) : '–'}</td><td class="n">${fmt(cv(tot.inv, mes))}</td><td class="n">${fmt(cv(-tot.resc, mes))}</td><td class="n">${fmt(cv(tot.rent, mes))}</td><td class="n">${fmt(cv(tot.a, mes))}</td><td></td></tr></tfoot></table></div>`,
    )
    return `<div class="two">${g1}${g2}</div>${t3}`
  }

  function render(data, u) {
    const all = data.rows
    const ind = (data.meta.extra && data.meta.extra.ind) || {}
    const meses = U.memo(data, 'meses', () => F.uniq(all.map((r) => r.mes)))
    const grps = U.memo(data, 'grps', () => ordenGrupos(F.uniq(all.map((r) => r.g))))
    const hayFF = U.memo(data, 'hayFF', () => all.some((r) => tipoOf(r) === 'ffmm'))
    const tipo = hayFF && (u.tipo === 'cc' || u.tipo === 'ffmm') ? u.tipo : ''
    const mes = u.mes && meses.includes(u.mes) ? u.mes : meses[meses.length - 1]
    let cmp = u.cmp === 'yoy' ? mismoMesAnoAnterior(mes) : u.cmp === 'custom' ? u.cmpMes : mesAnterior(meses, mes)
    if (!meses.includes(cmp)) cmp = ''
    const rowsT = all.filter((r) => (!u.g || r.g === u.g) && (!u.emp || r.rut + '|' + r.emp === u.emp) && (!u.ban || r.ban === u.ban))
    const rows = tipo ? rowsT.filter((r) => tipoOf(r) === tipo) : rowsT
    const cv = (v, m) => conv(v, m, u.cur, ind)
    const fmt = (v) => (v == null ? '–' : u.cur === 'uf' ? F.uf(v) : u.cur === 'usd' ? F.usd(v) : F.money(v))
    const abbr = (v) => (v == null ? '' : u.cur === 'clp' ? '$' + F.int(v / 1e6) + ' MM' : u.cur === 'uf' ? 'UF ' + F.int(v) : 'US$ ' + F.int(v / 1e3) + ' mil')
    const Var = (a, b) => {
      if (a == null || b == null) return '–'
      const d = a - b
      if (Math.abs(d) < 0.5 && u.cur === 'clp') return `<span class="vneu">${fmt(0)}</span>`
      if (Math.abs(d) < 0.005) return `<span class="vneu">${fmt(0)}</span>`
      return `<span class="${d < 0 ? 'ng' : 'pos'}">${(d > 0 ? '+' : '') + fmt(d)}</span>`
    }
    const VarP = (a, b) => {
      const t = F.varPct(a, b)
      if (t === '–' || t === '0 %') return `<span class="vneu">${t}</span>`
      return `<span class="${t.startsWith('-') ? 'ng' : 'pos'}">${t}</span>`
    }

    const cur = rows.filter((r) => r.mes === mes)
    const totS = sumMes(rows, mes)
    const isFF = (r) => tipoOf(r) === 'ffmm'
    const ffS = sumMes(rowsT, mes, isFF)
    const ccS = sumMes(rowsT, mes, (r) => !isFF(r))
    const curFF = rowsT.filter((r) => r.mes === mes && isFF(r))
    const T = cv(totS, mes)
    const Tp = cmp ? cv(sumMes(rows, cmp), cmp) : null
    const ix = ind[mes] || { uf: null, usd: null }
    const kEq = U.kpi('Equivalencias', `${ix.uf ? F.uf(totS / ix.uf) : 'UF –'}${ix.usd ? '<br>' + F.usd(totS / ix.usd) : ''}`, 'Saldo de ' + F.mesCorto(mes) + (ix.usd ? '' : ' · sin dólar en el archivo'), 'small')

    // evolución
    const [r1, r2] = rango(meses, u)
    const rng = meses.filter((m) => m >= r1 && m <= r2)
    const evo = rng.map((m) => ({ m, v: grps.map((g) => cv(sumMes(rows, m, (r) => r.g === g), m) || 0), t: cv(sumMes(rows, m), m) }))
    const maxE = Math.max(1, ...evo.map((e) => e.v.reduce((s, x) => s + Math.max(0, x), 0)))

    // por empresa
    const emps = porEmpresa(rows, mes, cmp)
      .map((e) => ({ ...e, va: cv(e.a, mes), vb: cmp ? cv(e.b, cmp) : null }))
      .sort((x, y) => (u.ord === 'var' ? (x.va ?? 0) - (x.vb ?? 0) - ((y.va ?? 0) - (y.vb ?? 0)) : (y.va ?? 0) - (x.va ?? 0)))
    const maxV = Math.max(1, ...emps.map((e) => Math.abs((e.va ?? 0) - (e.vb ?? 0))))

    // bancos
    const B = new Map()
    for (const r of cur) {
      const b = B.get(r.ban) || { ban: r.ban, n: 0, s: 0, ff: false }
      b.n++
      if (tipoOf(r) === 'ffmm') b.ff = true
      b.s += r.saldo
      B.set(r.ban, b)
    }
    const banks = [...B.values()].sort((x, y) => y.s - x.s)
    const maxB = Math.max(1, ...banks.map((b) => b.s))

    // ranking
    const conSaldo = emps.filter((e) => e.n)
    const top = [...conSaldo].sort((x, y) => y.a - x.a).slice(0, 5)
    const topSum = top.reduce((s, e) => s + e.a, 0)
    let acc = 0

    // histórico por empresa
    const MX = new Map()
    for (const r of rows) {
      if (!rng.includes(r.mes)) continue
      const k = r.rut + '|' + r.emp
      let e = MX.get(k)
      if (!e) MX.set(k, (e = { k, emp: r.emp, g: r.g, v: {}, acc: new Map() }))
      e.v[r.mes] = (e.v[r.mes] || 0) + r.saldo
      const ak = r.ent + ' · ' + r.cta
      const a = e.acc.get(ak) || {}
      a[r.mes] = (a[r.mes] || 0) + r.saldo
      e.acc.set(ak, a)
    }
    const last = rng[rng.length - 1]
    const mx = grps.map((g) => ({ g, list: [...MX.values()].filter((e) => e.g === g).sort((x, y) => (y.v[last] || 0) - (x.v[last] || 0)) })).filter((x) => x.list.length)
    const open = new Set(u.open)
    const mcell = (v, m) => `<td class="n">${v == null ? '' : fmt(cv(v, m))}</td>`
    const mcells = (get) => rng.map((m) => mcell(get(m), m)).join('')

    const still = sinMovimiento(rows, meses, mes)
    const i3 = meses.indexOf(mes)
    const last3 = i3 >= 2 ? meses.slice(i3 - 2, i3 + 1) : []

    const empOpts = U.memo(data, 'empOpts', () =>
      F.uniq(all.map((r) => r.rut + '|' + r.emp))
        .map((k) => [k, k.split('|')[1]])
        .sort((a, b) => a[1].localeCompare(b[1], 'es')),
    )
    const mesOpts = [...meses].reverse().map((m) => [m, F.mesLargo(m)])
    const banOpts = U.memo(data, 'banOpts', () => U.opts(F.uniq(all.map((r) => r.ban))))
    const mini = (name, value, label) =>
      `<select class="mini" data-k="${name}" id="k-${name}" aria-label="${label}">${meses.map((m) => `<option value="${m}"${m === value ? ' selected' : ''}>${F.mesCorto(m)}</option>`).join('')}</select>`

    const histBody =
      mx
        .map(
          ({ g, list }) =>
            `<tr class="grp"><td>${esc(g)}s</td>${mcells((m) => list.reduce((s, e) => s + (e.v[m] || 0), 0))}</tr>` +
            list
              .map((e) => {
                const op = open.has(e.k)
                return (
                  U.actRow('open', e.k, `<td><span class="tw" aria-hidden="true">${op ? '−' : '+'}</span>${esc(e.emp)}</td>${mcells((m) => e.v[m])}`, { title: op ? 'Ocultar cuentas' : 'Ver cuentas' }) +
                  (op ? [...e.acc.entries()].map(([ak, v]) => `<tr class="sub"><td>${esc(ak)}</td>${mcells((m) => v[m])}</tr>`).join('') : '')
                )
              })
              .join(''),
        )
        .join('') + `<tr class="grp"><td>Total</td>${mcells((m) => sumMes(rows, m))}</tr>`

    return `<div class="wrap">
      ${U.bar([
        U.field('Mes de cierre', U.select('mes', mes, mesOpts, { all: null }), '0 1 190px'),
        U.field(
          'Comparar con',
          U.select(
            'cmp',
            u.cmp,
            [
              ['prev', 'Mes anterior'],
              ['yoy', 'Mismo mes año anterior'],
              ['custom', 'Otro mes…'],
            ],
            { all: null },
          ),
          '0 1 210px',
        ),
        u.cmp === 'custom' ? U.field('Mes a comparar', U.select('cmpMes', u.cmpMes, mesOpts, { all: 'Elegir…' }), '0 1 190px') : '',
        U.field('Grupo', U.select('g', u.g, grps.map((g) => [g, g + 's'])), '0 1 170px'),
        U.field('Empresa', U.select('emp', u.emp, empOpts, { all: 'Todas' }), '1 1 240px'),
        U.field('Banco', U.select('ban', u.ban, banOpts), '0 1 190px'),
        hayFF ? U.field('Saldos', U.seg('tipo', tipo, [['', 'Todo'], ['cc', 'Cuentas'], ['ffmm', 'FFMM']], 'Saldos')) : '',
        U.field('Moneda', U.seg('cur', u.cur, [['clp', '$'], ['uf', 'UF'], ['usd', 'USD']], 'Moneda')),
      ])}
      <p class="ctx">Valores al cierre de ${F.mesLargo(mes)}${ix.uf ? ` · UF $${F.dec2(ix.uf)}` : ' · UF sin dato'}${ix.usd ? ` · Dólar observado $${F.dec2(ix.usd)}` : ' · dólar sin dato'}${
        cmp ? ` · comparado con ${F.mesLargo(cmp)}` : ' · sin mes de comparación disponible'
      }</p>
      ${U.kpis([
        U.kpi(
          tipo === 'ffmm' ? 'Saldo total fondos mutuos' : tipo === 'cc' || !hayFF ? 'Saldo total cuentas corrientes' : 'Disponible total (cuentas + FFMM)',
          fmt(T),
          `${!tipo && hayFF ? `Cuentas ${abbr(cv(ccS, mes))} · FFMM ${abbr(cv(ffS, mes))}` : `${cur.length} ${tipo === 'ffmm' ? 'fondos' : 'cuentas'}`}${cmp ? ` · var. ${Var(T, Tp)} (${VarP(T, Tp)})` : ''}`,
        ),
        ...(!tipo && hayFF
          ? [
              U.kpi('Cuentas corrientes', fmt(cv(ccS, mes)), `${F.pct(ccS, totS)} del disponible · ${cur.length - curFF.length} cuentas${cmp ? ` · ${VarP(cv(ccS, mes), cv(sumMes(rowsT, cmp, (r) => !isFF(r)), cmp))} vs ${F.mesCorto(cmp)}` : ''}`),
              U.kpi(
                'Fondos mutuos',
                fmt(cv(ffS, mes)),
                `${F.pct(ffS, totS)} del disponible · ${curFF.length} ${curFF.length === 1 ? 'fondo' : 'fondos'}${cmp ? ` · ${VarP(cv(ffS, mes), cv(sumMes(rowsT, cmp, isFF), cmp))} vs ${F.mesCorto(cmp)}` : ''}`,
              ),
            ]
          : []),
        ...(!tipo && hayFF ? [kEq] : []),
      ])}
      ${U.kpis([
        ...grps.map((g) => {
          const a = cv(sumMes(rows, mes, (r) => r.g === g), mes)
          const b = cmp ? cv(sumMes(rows, cmp, (r) => r.g === g), cmp) : null
          return U.kpi(esc(g) + 's', fmt(a), `${F.pct(sumMes(rows, mes, (r) => r.g === g), totS)} del total${cmp ? ` · ${VarP(a, b)} vs ${F.mesCorto(cmp)}` : ''}`)
        }),
        ...(!tipo && hayFF ? [] : [kEq]),
      ])}
      ${U.card(
        {
          title: 'Evolución del saldo al cierre de cada mes',
          sub: `<span style="display:inline-flex;gap:8px;align-items:center;flex-wrap:wrap">Desde ${mini('d1', r1, 'Desde')} hasta ${mini('d2', r2, 'Hasta')}</span>`,
        },
        `<div class="evo">${evo
          .map(
            (e) =>
              `<button type="button" data-k="mes" data-v="${e.m}" class="ev${e.m === mes ? ' sel' : e.m === cmp ? ' cmp' : ''}" aria-pressed="${e.m === mes}" aria-label="${esc(`${F.mesLargo(e.m)}: ${fmt(e.t)}`)}" title="${esc(
                `${F.mesLargo(e.m)}: ${fmt(e.t)}`,
              )}"><span class="et">${abbr(e.t)}</span><div class="ec">${grps
                .map((g, i) => ({ g, i, v: e.v[i] }))
                .reverse()
                .map(({ g, i, v }) => `<div style="height:${(Math.max(0, v) / maxE) * 100}%;background:${gColor(g, i)}"></div>`)
                .join('')}</div><span class="el">${F.mesCorto(e.m)}</span></button>`,
          )
          .join('')}</div>` +
          U.legend([
            ...grps.map((g, i) => ({ color: gColor(g, i), label: esc(g) + 's' })),
            { color: 'var(--acc)', outline: true, label: 'Mes seleccionado' },
            { color: '#E39B4F', dashed: true, label: 'Mes de comparación' },
            { label: 'Clic en una barra para elegir el mes' },
          ]),
      )}
      ${U.card(
        { title: `Saldo y variación por empresa · ${cmp ? F.mesCorto(cmp) + ' → ' : ''}${F.mesCorto(mes)}`, sub: U.seg('ord', u.ord, [['saldo', 'Por saldo'], ['var', 'Por variación']], 'Ordenar') },
        `<div class="scroll"><table class="cmp2" style="min-width:1100px"><thead><tr><th>Grupo</th><th>Empresa</th><th class="n">N° cuentas</th><th class="n">Saldo ${F.mesCorto(cmp)}</th><th class="n">Saldo ${F.mesCorto(
          mes,
        )}</th>${!tipo && hayFF ? '<th class="n">de ello FFMM</th>' : ''}<th class="n">Variación $</th><th class="n">Var. %</th><th class="dist">Variación (verde sube · rojo baja)</th></tr></thead><tbody>${emps
          .map((e) => {
            const d = (e.va ?? 0) - (e.vb ?? 0)
            const bar = cmp && Math.abs(d) > 0.5 ? `<div class="${d < 0 ? 'down' : 'up'}" style="width:${(Math.abs(d) / maxV) * 50}%;${d < 0 ? 'right' : 'left'}:50%"></div>` : ''
            return U.goRow(
              { rut: e.rut, m1: cmp || mes, m2: mes },
              `<td><span class="pill">${esc(e.g)}</span></td><td class="emp" title="${esc(e.emp)}">${esc(e.emp)}</td><td class="n">${e.n}</td><td class="n">${cmp ? fmt(e.vb) : '–'}</td><td class="n"><b>${fmt(e.va)}</b></td>${!tipo && hayFF ? `<td class="n">${e.f ? fmt(cv(e.f, mes)) : ''}</td>` : ''}<td class="n">${
                cmp ? Var(e.va, e.vb) : '–'
              }</td><td class="n">${cmp ? VarP(e.va, e.vb) : '–'}</td><td class="dist"><div class="vbar">${bar}</div></td>`,
            )
          })
          .join('')}</tbody><tfoot><tr><td colspan="2">Totales</td><td class="n">${cur.length}</td><td class="n">${cmp ? fmt(Tp) : '–'}</td><td class="n">${fmt(T)}</td>${!tipo && hayFF ? `<td class="n">${fmt(cv(ffS, mes))}</td>` : ''}<td class="n">${cmp ? Var(T, Tp) : '–'}</td><td class="n">${
          cmp ? VarP(T, Tp) : '–'
        }</td><td></td></tr></tfoot></table></div>`,
      )}
      <div class="two">
        ${U.card(
          { title: hayFF && tipo !== 'cc' ? 'Saldo por banco o administradora (exposición)' : 'Saldo por banco (exposición)', sub: F.mesLargo(mes) },
          `<div class="scroll"><table><thead><tr><th>${hayFF && tipo !== 'cc' ? 'Banco / administradora' : 'Banco'}</th><th class="n">Cuentas</th><th class="n">Saldo</th><th class="n">% total</th><th style="min-width:120px"><span class="sr">Barra</span></th></tr></thead><tbody>${banks
            .map((b) =>
              U.goRow({ ban: b.ban, m1: mes, m2: mes }, `<td>${esc(b.ban)}${b.ff ? ' <span class="pill">FFMM</span>' : ''}</td><td class="n">${b.n}</td><td class="n"><b>${fmt(cv(b.s, mes))}</b></td><td class="n">${F.pct(b.s, totS)}</td><td>${U.hbar(b.s, maxB)}</td>`),
            )
            .join('')}</tbody><tfoot><tr><td>Totales</td><td class="n">${cur.length}</td><td class="n">${fmt(T)}</td><td class="n">100 %</td><td></td></tr></tfoot></table></div>`,
        )}
        ${U.card(
          { title: 'Ranking: 5 empresas con mayor saldo', sub: hayFF && !tipo ? 'Concentración del disponible (cuentas + FFMM)' : 'Concentración de la caja' },
          `<div class="scroll"><table><thead><tr><th>#</th><th>Empresa</th><th class="n">Saldo</th><th class="n">% total</th><th class="n">% acumulado</th></tr></thead><tbody>${top
            .map((e, i) => {
              acc += e.a
              return `<tr><td>${i + 1}</td><td>${esc(e.emp)}</td><td class="n"><b>${fmt(e.va)}</b></td><td class="n">${F.pct(e.a, totS)}</td><td class="n">${F.pct(acc, totS)}</td></tr>`
            })
            .join('')}</tbody></table></div>
          <p class="mute" style="margin-top:12px;font-size:13.5px">Las ${top.length} empresas con más saldo concentran el <b style="color:var(--ink)">${F.pct(topSum, totS)}</b> de la caja; las otras ${Math.max(
            0,
            conSaldo.length - top.length,
          )} suman el ${F.pct(totS - topSum, totS)}.</p>`,
        )}
      </div>
      ${hayFF && tipo !== 'cc' ? ffmmSection({ data, rowsT, rng, mes, cmp, cv, fmt, abbr, u }) : ''}
      ${U.card(
        { title: `Histórico por empresa (${F.mesCorto(rng[0])} a ${F.mesCorto(last)})`, sub: 'Clic en una empresa para ver sus cuentas' },
        `<div class="tbox"><table class="mx"><thead><tr><th>Empresa</th>${rng.map((m) => `<th class="n${m === mes ? ' msel' : ''}">${F.mesCorto(m)}</th>`).join('')}</tr></thead><tbody>${histBody}</tbody></table></div>`,
      )}
      ${U.card(
        { title: 'Cuentas sin movimiento', sub: last3.length ? `Mismo saldo en ${F.mesCorto(last3[0])}, ${F.mesCorto(last3[1])} y ${F.mesCorto(last3[2])}` : 'Se necesitan al menos 3 meses' },
        still.length
          ? `<div class="scroll"><table><thead><tr><th>RUT</th><th>Empresa</th><th>Entidad financiera</th><th>Cuenta corriente</th><th class="n">Saldo ${F.mesCorto(mes)}</th><th class="n">Meses seguidos con este saldo</th></tr></thead><tbody>${still
              .map(
                ({ r, n }) =>
                  `<tr><td>${esc(r.rut)}</td><td>${esc(r.emp)}</td><td>${esc(r.ent)}</td><td>${esc(r.cta)}</td><td class="n">${fmt(cv(r.saldo, mes))}</td><td class="n">${n}</td></tr>`,
              )
              .join('')}</tbody></table></div><p class="mute" style="margin-top:12px;font-size:13.5px">Cerrar cuentas inactivas ahorra comisiones de mantención.</p>`
          : '<p class="mute">No hay cuentas con el mismo saldo en los últimos 3 meses.</p>',
      )}
    </div>`
  }

  MDA.registerModule({
    id: 'cierre-saldos',
    label: 'Cierre de Saldos',
    section: 'TESORERÍA',
    hint: 'Sube el Informe de Cierre de Saldos (NN._Informe_de_Cierre_Saldos_<Mes>_<Año>.xlsx, hoja “Saldo Mensual CtasCtes” con cuentas corrientes y fondos mutuos, más “Cartolas FFMM”). Puedes subir varios meses o años, de una vez o en distintos días: se acumulan en un histórico.',
    upload: 'history',
    parse,
    merge: mergeHistorico,
    calc: { bancoNormalizado, cierrePorMes, cartolas, tipoOf, ordenGrupos, mergeHistorico, conv, sumMes, mesAnterior, mismoMesAnoAnterior, porEmpresa, sinMovimiento },
    extraMeta(rows, parsed, ctx) {
      const ind = { ...((ctx.prev && ctx.prev.extra && ctx.prev.extra.ind) || {}) }
      // los indicadores del archivo más reciente prevalecen
      for (const p of [...parsed].sort((a, b) => String(a.corteSugerido).localeCompare(String(b.corteSugerido)))) Object.assign(ind, (p.extra && p.extra.ind) || {})
      const meses = F.uniq(rows.map((r) => r.mes))
      // cartolas de FFMM: los meses que trae cada archivo reemplazan a los anteriores (prevalece el más reciente)
      let cart = ((ctx.prev && ctx.prev.extra && ctx.prev.extra.cart) || []).slice()
      for (const p of [...parsed].sort((a, b) => String(a.corteSugerido).localeCompare(String(b.corteSugerido)))) {
        const c = (p.extra && p.extra.cart) || []
        const ms = new Set(c.map((x) => x.mes))
        cart = cart.filter((x) => !ms.has(x.mes)).concat(c)
      }
      return { ind: Object.fromEntries(Object.entries(ind).filter(([m]) => meses.includes(m))), meses, cart: cart.filter((x) => meses.includes(x.mes)) }
    },
    stamp(meta) {
      const ms = (meta.extra && meta.extra.meses) || []
      const a = ms[0]
      const b = ms[ms.length - 1]
      return {
        ok: ms.length > 0,
        html: `Último cierre: <b>${F.mesLargo(b)}</b> · histórico ${F.mesCorto(a)} a ${F.mesCorto(b)} (${ms.length} ${ms.length === 1 ? 'mes' : 'meses'}) · cargada ${F.fechaHora(meta.cargado)}`,
      }
    },
    report: {
      init: () => ({ mes: '', cmp: 'prev', cmpMes: '', g: '', emp: '', ban: '', tipo: '', cur: 'clp', d1: '', d2: '', ord: 'saldo', open: [] }),
      render,
      /** El rango del gráfico nunca queda invertido. */
      onChange(u, key, data) {
        const meses = F.uniq(data.rows.map((r) => r.mes))
        const [r1, r2] = rango(meses, u)
        if (key === 'd1' && r2 < u.d1) u.d2 = u.d1
        if (key === 'd2' && r1 > u.d2) u.d1 = u.d2
      },
      actions: {
        open: (u, k) => (u.open = u.open.includes(k) ? u.open.filter((x) => x !== k) : [...u.open, k]),
      },
    },
    base: {
      prep: (rows, meta) => {
        const ind = (meta.extra && meta.extra.ind) || {}
        return rows.map((r) => {
          const x = ind[r.mes]
          return { ...r, uf: x && x.uf ? r.saldo / x.uf : null, usd: x && x.usd ? r.saldo / x.usd : null }
        })
      },
      filters: [
        { type: 'select', name: 'tipo', label: 'Tipo', flex: '0 1 170px', options: (rows) => F.uniq(rows.map(tipoOf)).map((t) => [t, TIPO_LBL[t] || t]) },
        { type: 'select', name: 'g', label: 'Grupo', flex: '0 1 160px', options: (rows) => U.opts(ordenGrupos(F.uniq(rows.map((r) => r.g)))) },
        { type: 'select', name: 'emp', label: 'Empresa', flex: '1 1 260px', options: (rows) => U.opts(F.uniq(rows.map((r) => r.emp))) },
        { type: 'text', name: 'rut', label: 'RUT empresa', flex: '0 1 150px', placeholder: '76.754.384-0' },
        { type: 'select', name: 'ban', label: 'Banco', flex: '0 1 190px', options: (rows) => U.opts(F.uniq(rows.map((r) => r.ban))) },
        { type: 'select', name: 'ent', label: 'Entidad financiera', flex: '0 1 200px', options: (rows) => U.opts(F.uniq(rows.map((r) => r.ent))) },
        { type: 'text', name: 'cta', label: 'Cuenta o fondo', flex: '0 1 160px' },
        { type: 'month', name: 'm1', label: 'Mes desde', flex: '0 1 170px' },
        { type: 'month', name: 'm2', label: 'Mes hasta', flex: '0 1 170px' },
      ],
      match: (r, f) =>
        (!f.tipo || tipoOf(r) === f.tipo) &&
        (!f.g || r.g === f.g) &&
        (!f.emp || r.emp === f.emp) &&
        F.rutContains(r.rut, f.rut) &&
        (!f.ban || r.ban === f.ban) &&
        (!f.ent || r.ent === f.ent) &&
        F.contains(r.cta, f.cta) &&
        (!f.m1 || r.mes >= f.m1) &&
        (!f.m2 || r.mes <= f.m2),
      count: (rows) => {
        const ms = F.uniq(rows.map((r) => r.mes))
        return F.int(rows.length) + ' saldos · ' + ms.length + (ms.length === 1 ? ' mes · total ' + F.money(rows.reduce((s, r) => s + r.saldo, 0)) : ' meses')
      },
      minWidth: 1300,
      defaultSort: { key: 'mes', dir: -1 },
      columns: [
        { key: 'mes', label: 'Mes', cell: (r) => F.mesLargo(r.mes), value: (r) => r.mes },
        { key: 'tipo', label: 'Tipo', value: tipoOf, cell: (r) => TIPO_LBL[tipoOf(r)] },
        { key: 'g', label: 'Grupo', cell: (r) => `<span class="pill">${esc(r.g)}</span>` },
        { key: 'rut', label: 'RUT' },
        { key: 'emp', label: 'Empresa', wrap: true },
        { key: 'ent', label: 'Entidad financiera' },
        { key: 'ban', label: 'Banco / administradora' },
        { key: 'cta', label: 'Cuenta corriente / fondo' },
        { key: 'saldo', label: 'Saldo cierre', num: true, cell: (r) => `<b class="${r.saldo < 0 ? 'ng' : ''}">${F.money(r.saldo)}</b>` },
        { key: 'uf', label: 'Equivalente UF', num: true, cell: (r) => (r.uf == null ? '–' : F.dec2(r.uf)) },
        { key: 'usd', label: 'Equivalente USD', num: true, cell: (r) => (r.usd == null ? '–' : F.dec2(r.usd)) },
      ],
    },
  })
})((window.MDA = window.MDA || {}))
