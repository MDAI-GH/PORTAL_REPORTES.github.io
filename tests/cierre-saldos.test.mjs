import { describe, it } from 'node:test'
import assert from 'node:assert/strict'
import { book, loadSample, MDA, mod, plain, round, sample } from './helpers.mjs'

const M = mod('cierre-saldos')
const { bancoNormalizado, mergeHistorico, sinMovimiento, sumMes, conv } = M.calc
const { buildDataset } = MDA.upload
const FILE = '11._Informe_de_Cierre_Saldos_Noviembre_2026.xlsx'

describe('Cierre de Saldos · transformación', () => {
  it('normaliza bancos', () => {
    assert.equal(bancoNormalizado('Banco Santander 1'), 'Banco Santander')
    assert.equal(bancoNormalizado('Banco Santander USD'), 'Banco Santander')
    assert.equal(bancoNormalizado('Banco Itau'), 'Banco Itaú')
    assert.equal(bancoNormalizado('Banco Chile'), 'Banco de Chile')
    assert.equal(bancoNormalizado('Banco BCI '), 'Banco BCI')
  })
  const H = [null, 'RUT', 'EMPRESA', 'Entidad Financiera', 'Cuenta Corriente', 46023, 46054, 46082]
  const wb = book({
    'Cierre Mensual Saldos': [
      [null, 'Bancos Gestoras'],
      H,
      [null, '1-9', 'emp  uno ', 'Banco Santander 1', '11', 10, 20, 20],
      [null, null, null, null, 'Totales', 10, 20, 20],
      [null, 'Bancos Inmobiliarias'],
      H,
      [null, '2-7', 'Dos', 'Banco Santander 1', '22', null, 5, 5],
      [null, '2-7', 'Dos', 'Banco Itau', '23', 0, 0, 5],
    ],
    UF: [
      ['DIA', 'UF'],
      [46022, 39000],
      [46053, 39100],
      [46054, 39200],
      [46081, 39300],
    ],
  })
  const p = M.parse(wb)
  it('formato largo; celdas vacías no son cero; un título no es una fila de datos', () => {
    assert.deepEqual(
      plain(p.rows.filter((r) => r.rut === '2-7' && r.cta === '22').map((r) => r.mes)),
      ['2026-02', '2026-03'],
    )
    const r = p.rows.find((x) => x.rut === '1-9')
    assert.equal(r.g, 'Gestora')
    assert.equal(r.emp, 'EMP UNO')
    assert.equal(r.ban, 'Banco Santander')
    assert.equal(p.rows.filter((x) => x.g === 'Inmobiliaria').length, 5)
    assert.equal(p.fc, '2026-03')
  })
  it('UF de cierre = último valor del mes', () => {
    assert.equal(p.ind['2026-01'].uf, 39100) // 31-01-2026
    assert.equal(p.ind['2026-02'].uf, 39300)
  })
  it('histórico: prevalece el archivo cuyo último mes es más reciente', () => {
    const r = (mes, saldo, fc, cta = '1') => ({ mes, g: 'Gestora', rut: '1', emp: 'E', ent: 'B', ban: 'B', cta, saldo, fc })
    const old = [r('2026-01', 1, '2026-02'), r('2026-02', 2, '2026-02'), r('2026-02', 9, '2026-02', '2')]
    const nuevo = [r('2026-02', 3, '2026-03'), r('2026-03', 4, '2026-03')]
    const m = mergeHistorico(old, nuevo)
    assert.deepEqual(
      plain(m.map((x) => [x.mes, x.saldo])),
      [
        ['2026-01', 1],
        ['2026-02', 3],
        ['2026-03', 4],
      ],
    )
    const m2 = mergeHistorico(m, [r('2026-02', 7, '2026-02')])
    assert.equal(m2.find((x) => x.mes === '2026-02').saldo, 3)
  })
  it('cuentas sin movimiento', () => {
    assert.equal(sinMovimiento(p.rows, ['2026-01', '2026-02', '2026-03'], '2026-03').length, 0)
  })
})

describe('Cierre de Saldos · cifras de control (' + FILE + ')', { skip: !sample(FILE) }, () => {
  const p = sample(FILE) ? M.parse(loadSample(FILE), FILE) : null
  it('noviembre 2026: total, gestoras, inmobiliarias, UF, USD y variación vs octubre', () => {
    const rows = p.rows
    assert.equal(p.fc, '2026-11')
    assert.equal(sumMes(rows, '2026-11'), 2079711720)
    assert.equal(sumMes(rows, '2026-11', (r) => r.g === 'Gestora'), 92448125)
    assert.equal(sumMes(rows, '2026-11', (r) => r.g === 'Inmobiliaria'), 1987263595)
    assert.deepEqual(plain(p.ind['2026-11']), { uf: 41439.89, usd: 1033.62 })
    assert.equal(round(conv(2079711720, '2026-11', 'uf', p.ind), 2), 50186.23)
    assert.equal(round(conv(2079711720, '2026-11', 'usd', p.ind)), 2012066)
    const v = sumMes(rows, '2026-11') - sumMes(rows, '2026-10')
    assert.equal(v, -266695295)
    assert.equal(round((v / sumMes(rows, '2026-10')) * 100, 1), -11.4)
    assert.equal(sumMes(rows, '2026-08'), 3347663884)
  })
  it('histórico ene-2026 a nov-2026 (11 meses) y fecha de corte sugerida', () => {
    const ds = buildDataset(M, { modId: M.id, corte: '2026-11-30', items: [{ name: FILE, parsed: p }] }, { corte: '2026-11-30', usuario: 'x', prev: null })
    assert.equal(ds.meta.extra.meses.length, 11)
    assert.equal(ds.meta.extra.meses[0], '2026-01')
    assert.equal(Object.keys(ds.meta.extra.ind).length, 11)
    const again = buildDataset(M, { modId: M.id, corte: '2026-11-30', items: [{ name: FILE, parsed: p }] }, { corte: '2026-11-30', usuario: 'x', prev: ds })
    assert.equal(again.rows.length, ds.rows.length)
    assert.match(M.stamp(ds.meta).html, /Noviembre 2026.*ene-2026 a nov-2026 \(11 meses\)/)
    const html = M.report.render(ds, M.report.init())
    assert.match(html, /\$2\.079\.711\.720/)
  })
})

// ---------- formato con fondos mutuos (hoja «Saldo Mensual CtasCtes» + «Cartolas FFMM») ----------
const HDR = (c) => ['RUT', 'EMPRESA', 'Entidad Financiera', c, 46143, 46174] // 2026-05, 2026-06
const libroFF = () =>
  book({
    'Saldo Mensual CtasCtes': [
      ['Informe Cierre de Saldos'],
      ['Bancos Inversoras'],
      HDR('Cuenta Corriente'),
      ['77.576.185-7', 'MKF INVERSIONES SPA', 'Banco Santander 1', '911', 100, 200],
      [null, null, null, 'Totales', 100, 200],
      ['Bancos Gestoras'],
      HDR('Cuenta Corriente'),
      ['76.754.384-0', 'MDA GESTION SPA', 'Banco Santander 1', '720', 1000, 1500],
      ['77.576.185-7', 'MKF INVERSIONES SPA', 'Banco BCI', '636', 50, 60],
      ['Bancos Inmobiliarias'],
      HDR('Cuenta Corriente'),
      ['77.618.641-4', 'INMOBILIARIA CUMBRES SPA', 'Banco Santander 1', '892', 5000, 7000],
      ['Fondos Mutuos'],
      HDR('Fondo / Serie'),
      ['76.754.384-0', 'MDA GESTION SPA', 'Santander Asset Management', 'MONEY MARKET - UNIVERSAL', null, 300],
      ['77.139.526-0', 'INMOBILIARIA LAS PATAGUAS SPA', 'Santander Asset Management', 'RENTA CORTO PLAZO - EJECUTIVA', 900, 950],
      [null, null, null, 'Totales', 900, 1250],
      [null, null, null, 'Total cuentas corrientes + FFMM', 7050, 10010],
    ],
    'Cartolas FFMM': [
      ['Detalle de cartolas'],
      ['RUT', 'EMPRESA', 'Administradora', 'Fondo Mutuo', 'Serie', 'Cuenta', 'Mes', 'Período desde', 'Período hasta', 'Saldo inicial $', 'Cuotas iniciales', 'Valor cuota inicial', 'Inversiones $', 'Rescates $', 'Rentabilidad $', 'Saldo final $'],
      ['77.139.526-0', 'INMOBILIARIA LAS PATAGUAS SPA', 'Santander Asset Management', 'RENTA CORTO PLAZO', 'EJECUTIVA', '00', 46174, 46174, 46203, 900, 1, 1, 100, 60, 10, 950],
      ['76.754.384-0', 'MDA GESTION SPA', 'Santander Asset Management', 'MONEY MARKET', 'UNIVERSAL', '01', 46174, 46174, 46203, 0, 0, 0, 299, 0, 1, 300],
      [null, null, null, null, null, 'Totales', null, null, null, null, null, null, 399, 60, 11],
    ],
  })

describe('Cierre de Saldos · fondos mutuos', () => {
  const p = M.parse(libroFF(), '11._Informe_de_Cierre_Saldos_Jun_2026.xlsx')
  const r = plain(p.rows)
  const jun = r.filter((x) => x.mes === '2026-06')
  const s = (f) => jun.filter(f).reduce((a, x) => a + x.saldo, 0)
  it('lee el bloque Fondos Mutuos como tipo ffmm, aparte de las cuentas corrientes', () => {
    assert.equal(s((x) => x.tipo === 'cc'), 200 + 1500 + 60 + 7000)
    assert.equal(s((x) => x.tipo === 'ffmm'), 1250)
    // celda vacía de mayo: el fondo no existía (no es cero)
    assert.equal(r.filter((x) => x.mes === '2026-05' && x.tipo === 'ffmm').length, 1)
    assert.equal(jun.find((x) => x.cta === 'MONEY MARKET - UNIVERSAL').ban, 'Santander Asset Management')
  })
  it('cada empresa va completa en el primer bloque donde aparece; un fondo toma el grupo de su empresa', () => {
    assert.deepEqual([...new Set(jun.filter((x) => x.emp.startsWith('MKF')).map((x) => x.g))], ['Inversora'])
    assert.equal(jun.find((x) => x.tipo === 'ffmm' && x.emp === 'MDA GESTION SPA').g, 'Gestora')
    // sin cuenta corriente: por su nombre
    assert.equal(jun.find((x) => x.emp.includes('PATAGUAS')).g, 'Inmobiliaria')
  })
  it('lee las cartolas: inversiones, rescates y rentabilidad del mes', () => {
    const c = plain(p.extra.cart)
    assert.equal(c.length, 2)
    assert.deepEqual([c[0].mes, c[0].inv, c[0].resc, c[0].rent, c[0].fin], ['2026-06', 100, 60, 10, 950])
  })
  it('el informe suma cuentas + FFMM y trae los gráficos de fondos mutuos; el filtro Saldos los separa', () => {
    const ds = buildDataset(M, { items: [{ name: 'x.xlsx', parsed: p }] }, { corte: '2026-06-30', usuario: 't', prev: null })
    assert.ok(ds.meta.extra.cart.length === 2)
    const html = M.report.render(ds, M.report.init())
    for (const t of ['Disponible total (cuentas + FFMM)', 'Fondos mutuos: saldo al cierre de cada mes', 'Fondos mutuos: movimientos y rentabilidad', 'Fondos mutuos al cierre de Junio 2026'])
      assert.ok(html.includes(t), t)
    assert.ok(html.includes('$10.010'))
    const cc = M.report.render(ds, { ...M.report.init(), tipo: 'cc' })
    assert.ok(cc.includes('Saldo total cuentas corrientes') && cc.includes('$8.760') && !cc.includes('Fondos mutuos: movimientos'))
    const fm = M.report.render(ds, { ...M.report.init(), tipo: 'ffmm' })
    assert.ok(fm.includes('Saldo total fondos mutuos') && fm.includes('$1.250'))
  })
  it('las cuentas sin movimiento no incluyen fondos mutuos', () => {
    const still = sinMovimiento(p.rows, ['2026-04', '2026-05', '2026-06'], '2026-06')
    assert.ok(still.every((x) => x.r.tipo === 'cc'))
  })
})

const FILE2 = '11._Informe_de_Cierre_Saldos_Nov_2026.xlsx'
describe('Cierre de Saldos · cifras de control con FFMM (' + FILE2 + ')', { skip: !sample(FILE2) }, () => {
  it('cuadra con el Resumen Empresarial del Excel', () => {
    const p = M.parse(loadSample(FILE2), FILE2)
    const nov = plain(p.rows).filter((x) => x.mes === '2026-11')
    const s = (g, t) => nov.filter((x) => (!g || x.g === g) && x.tipo === t).reduce((a, x) => a + x.saldo, 0)
    assert.equal(s('', 'cc'), 2113517049)
    assert.equal(s('', 'ffmm'), 476750876)
    assert.equal(s('', 'cc') + s('', 'ffmm'), 2590267925)
    assert.deepEqual([s('Inversora', 'cc'), s('Gestora', 'cc'), s('Inmobiliaria', 'cc')], [45081855, 81171599, 1987263595])
    assert.deepEqual([s('Inversora', 'ffmm'), s('Gestora', 'ffmm'), s('Inmobiliaria', 'ffmm')], [412412460, 11120373, 53218043])
    const cart = plain(p.extra.cart)
    assert.equal(cart.filter((c) => c.mes === '2026-11').reduce((a, c) => a + c.rent, 0), 1624686)
    assert.equal(cart.reduce((a, c) => a + c.inv, 0), 700000000)
  })
})
