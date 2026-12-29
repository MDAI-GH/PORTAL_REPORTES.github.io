import { describe, it } from 'node:test'
import assert from 'node:assert/strict'
import { book, loadSample, MDA, mod, plain, sample } from './helpers.mjs'

const M = mod('flujo')
const { porMes, saldos } = M.calc
const { buildDataset } = MDA.upload

// 4 semanas: 2 en noviembre (caja real) y 2 en diciembre (proyectadas)
const S = [46328, 46335, 46363, 46370] // 2026-11-02, 2026-11-09, 2026-12-07, 2026-12-14
const libro = () =>
  book({
    'FLUJO SEMANAL 52S': [
      ['FLUJO DE CAJA SEMANAL'],
      ['UF del día', 40000],
      ['Tipo', 'Concepto', 'Naturaleza', ...S],
      [null, 'Semana', null, '02/11 - 08/11', '09/11 - 15/11', '07/12 - 13/12', '14/12 - 20/12'],
      [null, 'Mes (según el lunes de la semana)', null, 46327, 46327, 46357, 46357],
      ['INGRESOS'],
      ['INGRESOS', 'Cumbres', 'Ingreso', 100, 0, 50, 0],
      ['INGRESOS', 'Rescate FFMM', 'Ingreso', 0, 30, 0, 0],
      ['SUBTOTAL', 'Subtotal ingresos operacionales', 'Subtotal', 100, 30, 50, 0],
      ['TOTAL', 'TOTAL INGRESOS', 'Total', 100, 30, 50, 0],
      ['EGRESOS GESTORAS'],
      ['EGRESOS', 'Remuneraciones', 'Egreso', -40, 0, -40, 0],
      ['SUBTOTAL', 'Total remuneraciones', 'Subtotal', -40, 0, -40, 0],
      ['EGRESOS', 'Inversión FFMM', 'Egreso', -200, 0, 0, 0],
      ['SUBTOTAL', 'Total extraordinarios', 'Subtotal', -200, 0, 0, 0],
      ['EGRESOS', 'Devolución Préstamos Inversionistas', 'Egreso', 0, 0, 0, -20],
      ['SUBTOTAL', 'Total devolución préstamos/Aportes inversionistas', 'Subtotal', 0, 0, 0, -20],
      ['TOTAL', 'TOTAL EGRESOS', 'Total', -240, 0, -40, -20],
      ['DEUDA', 'Préstamos inversionistas – saldo deuda', 'Saldo', -500, -500, -500, -480],
      ['CAJA', 'FLUJO NETO SEMANAL (sin FFMM)', 'Resultado', -140, 30, 10, -20],
      ['CAJA', 'SALDO INICIAL', 'Caja', 300, 160, 190, 200],
      ['CAJA', 'SALDO FINAL ACUMULADO', 'Caja', 160, 190, 200, 180],
      ['CAJA', 'Origen del saldo inicial', null, 'Caja real', 'Caja real', 'Proyectado', 'Proyectado'],
      ['GESTORAS', 'SSCC', 'Saldo caja', 200, 100],
      ['GESTORAS', 'Inversiones', 'Saldo caja', 100, 60],
      ['GESTORAS', 'FFMM (saldo inversión)', 'Saldo FFMM', null, 170],
      ['EGRESOS INMOBILIARIAS', '(informativo, no suma al flujo de gestoras)'],
      ['EGRESOS', 'Proveedores Cumbres', 'Egreso', -999, -999, -999, -999],
    ],
    'BD MOVIMIENTOS': [
      ['BASE DE DATOS DE MOVIMIENTOS'],
      ['Fecha pago / cobro', 'Concepto', 'Monto $ (positivo)', 'Estado', 'Empresa', 'Contraparte (proveedor)', 'N° Doc', 'Detalle', 'Semana', 'Mes', 'Tipo', 'Grupo', 'Bloque', 'Monto flujo $'],
      [46335, 'Remuneraciones', 40, 'Real', 'MDA Gestión SpA', '-', '-', 'pagado', null, null, 'Egreso', 'Remuneraciones', 'GESTORAS', -40],
      [46363, 'Remuneraciones', 40, 'Proyectado', 'MDA Gestión SpA', 'Personal', '-', 'dic', null, null, 'Egreso', 'Remuneraciones', 'GESTORAS', -40],
      [46363, 'Cumbres', 50, 'Proyectado', '-', 'Inmob. Cumbres', '-', 'cobro', null, null, 'Ingreso', 'Ingresos operacionales', 'GESTORAS', 50],
      [46364, 'Proveedores Cumbres', 999, 'Proyectado', '-', '-', '-', '', null, null, 'Egreso', 'Inmobiliaria Cumbres', 'INMOBILIARIAS', -999],
    ],
    CATALOGO: [['CATÁLOGO'], ['Fecha de hoy', 46359]],
  })

describe('Flujo de Caja · lectura', () => {
  const p = M.parse(libro(), 'Flujo_Final_03.12.2026.xlsx')
  const sem = plain(p.rows.filter((r) => r.t === 'sem'))
  const lin = plain(p.rows.filter((r) => r.t === 'lin'))
  it('lee semanas, meses, saldos y origen; no lee los bloques de inmobiliarias', () => {
    assert.deepEqual(
      sem.map((s) => [s.lunes, s.mes, s.ini, s.fin, s.origen]),
      [
        ['2026-11-02', '2026-11', 300, 160, 'real'],
        ['2026-11-09', '2026-11', 160, 190, 'real'],
        ['2026-12-07', '2026-12', 190, 200, 'proy'],
        ['2026-12-14', '2026-12', 200, 180, 'proy'],
      ],
    )
    assert.equal(lin.length, 5)
    assert.ok(!lin.some((r) => /Cumbres/.test(r.con) && r.tipo === 'egr'))
    assert.deepEqual(plain(p.extra), { uf: 40000, hoy: '2026-12-03', descuadre: 0 })
  })
  it('asigna el grupo según el subtotal y marca los movimientos de FFMM', () => {
    const g = Object.fromEntries(lin.map((r) => [r.con, [r.grupo, r.ffmm]]))
    assert.deepEqual(g['Remuneraciones'], ['Remuneraciones', false])
    assert.deepEqual(g['Inversión FFMM'], ['Extraordinarios', true])
    assert.deepEqual(g['Rescate FFMM'], ['Ingresos operacionales', true])
  })
  it('separa gestoras, inversoras y FFMM en la caja real', () => {
    const s = saldos(sem[1])
    assert.deepEqual([s.G, s.I, s.FF, s.T], [100, 60, 170, 330])
  })
  it('agrega por mes como la hoja FLUJO TRIMESTRAL', () => {
    const nov = porMes(sem, lin, '2026-11')
    const tot = (t) => lin.filter((r) => r.tipo === t).reduce((a, r) => a + nov.val(r), 0)
    assert.deepEqual([nov.ini, tot('ing'), tot('egr'), nov.neto, nov.fin, nov.ajuste], [300, 130, -240, -110, 190, 0])
    assert.equal(nov.cajaFFMM, 330)
    assert.equal(porMes(sem, lin, '2026-12').estado, 'Proyectado')
  })
  it('lee solo los movimientos proyectados de gestoras', () => {
    const mov = plain(p.rows.filter((r) => r.t === 'mov'))
    assert.deepEqual(
      mov.map((m) => [m.f, m.con, m.m]),
      [
        ['2026-12-07', 'Remuneraciones', -40],
        ['2026-12-07', 'Cumbres', 50],
      ],
    )
  })
  it('el informe trae cajas resumen, KPI y gráficos; sin base de datos', () => {
    const ds = buildDataset(M, { items: [{ name: 'x.xlsx', parsed: p }] }, { corte: p.corteSugerido, usuario: 't', prev: null })
    const html = M.report.render(ds, M.report.init())
    for (const t of ['Gestoras', 'Inversoras', 'Fondos mutuos (FFMM)', 'Disponible total', '$330', 'Punto más bajo de caja', 'Caja semanal: real y proyectada', 'Flujo mensual', 'Próximos pagos y cobros'])
      assert.ok(html.includes(t), t)
    // ingresos proyectados de diciembre sin rescates de FFMM
    assert.ok(html.includes('$50'))
    const uf = M.report.render(ds, { ...M.report.init(), cur: 'uf' })
    assert.ok(uf.includes('UF 0,01'))
    assert.equal(M.base, undefined)
  })
  it('avisa si el archivo no es el flujo', () => {
    assert.throws(() => M.parse(book({ Hoja1: [['x']] }), 'otro.xlsx'), /FLUJO SEMANAL/)
  })
})

const FILE = 'Flujo_Final_30.11.2026_V2.xlsx'
describe('Flujo de Caja · cifras de control (' + FILE + ')', { skip: !sample(FILE) }, () => {
  it('cuadra con FLUJO TRIMESTRAL y BD CAJA', () => {
    const p = M.parse(loadSample(FILE), FILE)
    const sem = plain(p.rows.filter((r) => r.t === 'sem'))
    const lin = plain(p.rows.filter((r) => r.t === 'lin'))
    const esp = {
      '2026-11': [691949153, 581264593, -1148883109, 124330637],
      '2026-12': [124330637, 120000000, -239531816, 4798821],
      '2027-01': [4798821, 352000000, -220294586, 136504235],
      '2027-02': [136504235, 0, -139786772, -3282537],
    }
    for (const [m, e] of Object.entries(esp)) {
      const x = porMes(sem, lin, m)
      const t = (k) => lin.filter((r) => r.tipo === k).reduce((a, r) => a + x.val(r), 0)
      assert.deepEqual([x.ini, Math.round(t('ing')), Math.round(t('egr')), x.fin], e, m)
    }
    const s = saldos(sem.find((x) => x.lunes === '2026-11-30'))
    assert.deepEqual([s.G, s.I, s.FF, s.T], [86327722, 39164584, 412366843, 537859149])
    assert.equal(p.extra.hoy, '2026-12-02')
    assert.equal(p.extra.descuadre, 0)
  })
})
