import { useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import {
  Bar,
  BarChart,
  CartesianGrid,
  Legend,
  ResponsiveContainer,
  Pie,
  PieChart,
  Cell,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts'
import jsPDF from 'jspdf'
import html2canvas from 'html2canvas'
import autoTable from 'jspdf-autotable'
import './App.css'

type RawRow = {
  'Data transação'?: string | number
  'Valor faturado'?: number | string
  'Valor pagamento'?: number | string
  Localizador?: string
  Hotel?: string
  Cidade?: string
  'Check-in'?: string | number
  'Check-out'?: string | number
  'Hóspede'?: string
  Autorizador?: string
  'Centro de custo'?: string
  Solicitante?: string
  Taxas?: number | string
  Extras?: number | string
  'Produto Consumido'?: string
  Diária?: number | string
  ISS?: number | string
  Excedentes?: number | string
  'Produto Consumido Excedente'?: string
  [key: string]: unknown
}

type CleanRow = {
  dataTransacao: Date | null
  valorFaturado: number
  valorPagamento: number
  localizador: string
  hotel: string
  cidade: string
  checkIn: Date | null
  checkOut: Date | null
  hospede: string
  autorizador: string
  centroCusto: string
  solicitante: string
  taxas: number
  extras: number
  produtoConsumido: string
  diaria: number
  iss: number
  excedentes: number
  produtoConsumidoExcedente: string
}

type Filters = {
  hotel: string
  cidade: string
  centroCusto: string
  produtoConsumido: string
  hospede: string
  dataInicio: string
  dataFim: string
}

function parseNumber(value: unknown): number {
  if (value == null) return 0
  if (typeof value === 'number') return value
  if (typeof value !== 'string') return 0

  const normalized = value.replace(/\./g, '').replace(',', '.')
  const parsed = Number(normalized)
  return Number.isNaN(parsed) ? 0 : parsed
}

function parseExcelDate(value: unknown): Date | null {
  if (!value) return null

  if (typeof value === 'number') {
    // Datas do Excel vêm como números (dias desde 1899-12-30)
    const excelEpoch = new Date(1899, 11, 30)
    const result = new Date(excelEpoch.getTime() + value * 24 * 60 * 60 * 1000)
    return result
  }

  if (typeof value === 'string') {
    const [dia, mes, ano] = value.split(/[\/\-]/)
    if (dia && mes && ano) {
      const d = Number(dia)
      const m = Number(mes) - 1
      const y = Number(ano.length === 2 ? `20${ano}` : ano)
      const dt = new Date(y, m, d)
      return Number.isNaN(dt.getTime()) ? null : dt
    }
    const parsed = new Date(value)
    return Number.isNaN(parsed.getTime()) ? null : parsed
  }

  return null
}

function formatDateLabel(date: Date | null): string {
  if (!date) return ''
  return date.toLocaleDateString('pt-BR')
}

function normalizeHeader(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, '')
}

function getStringField(row: RawRow, candidates: string[]): string {
  const keys = Object.keys(row)
  for (const key of keys) {
    const normalizedKey = normalizeHeader(key)
    for (const candidate of candidates) {
      if (normalizedKey === normalizeHeader(candidate)) {
        const value = row[key]
        return value == null ? '' : String(value)
      }
    }
  }
  return ''
}

function App() {
  const [rows, setRows] = useState<CleanRow[]>([])
  const [exportingPdf, setExportingPdf] = useState(false)
  const [filters, setFilters] = useState<Filters>({
    hotel: '',
    cidade: '',
    centroCusto: '',
    produtoConsumido: '',
    hospede: '',
    dataInicio: '',
    dataFim: '',
  })
  const [error, setError] = useState<string | null>(null)

  function handleFileChange(event: React.ChangeEvent<HTMLInputElement>) {
    const file = event.target.files?.[0]
    if (!file) return

    setError(null)

    const reader = new FileReader()
    reader.onload = (e) => {
      const data = e.target?.result
      if (!data) return

      try {
        const workbook = XLSX.read(data, { type: 'array' })
        const sheetName = workbook.SheetNames[0]
        const sheet = workbook.Sheets[sheetName]
        const json = XLSX.utils.sheet_to_json<RawRow>(sheet, { defval: null })

        const clean: CleanRow[] = json.map((row) => ({
          dataTransacao: parseExcelDate(row['Data transação']),
          valorFaturado: parseNumber(row['Valor faturado']),
          valorPagamento: parseNumber(row['Valor pagamento']),
          localizador: String(row.Localizador ?? ''),
          hotel: String(row.Hotel ?? ''),
          cidade: String(row.Cidade ?? ''),
          checkIn: parseExcelDate(row['Check-in']),
          checkOut: parseExcelDate(row['Check-out']),
          hospede: String(row['Hóspede'] ?? ''),
          autorizador: String(row.Autorizador ?? ''),
          centroCusto: String(row['Centro de custo'] ?? ''),
          solicitante: String(row.Solicitante ?? ''),
          taxas: parseNumber(row.Taxas),
          extras: parseNumber(row.Extras),
          produtoConsumido: getStringField(row, [
            'Produto Consumido',
            'Produto consumido',
            'Produto  Consumido',
          ]),
          diaria: parseNumber(row.Diária),
          iss: parseNumber(row.ISS),
          excedentes: parseNumber(row.Excedentes),
          produtoConsumidoExcedente: getStringField(row, [
            'Produto Consumido Excedente',
            'Produto consumido excedente',
          ]),
        }))

        setRows(clean)
      } catch (err) {
        console.error(err)
        setError('Não foi possível ler o arquivo. Confira se é um Excel válido.')
      }
    }

    reader.readAsArrayBuffer(file)
  }

  function updateFilter<K extends keyof Filters>(key: K, value: Filters[K]) {
    setFilters((prev) => ({ ...prev, [key]: value }))
  }

  const filteredRows = useMemo(() => {
    return rows.filter((row) => {
      if (filters.hotel && row.hotel !== filters.hotel) return false
      if (filters.cidade && row.cidade !== filters.cidade) return false
      if (filters.centroCusto && row.centroCusto !== filters.centroCusto) return false
      if (
        filters.produtoConsumido &&
        row.produtoConsumido !== filters.produtoConsumido
      )
        return false

      if (filters.hospede && row.hospede !== filters.hospede) return false

      if (filters.dataInicio) {
        const di = new Date(filters.dataInicio)
        if (row.dataTransacao && row.dataTransacao < di) return false
      }
      if (filters.dataFim) {
        const df = new Date(filters.dataFim)
        if (row.dataTransacao && row.dataTransacao > df) return false
      }

      return true
    })
  }, [rows, filters])

  const totalValorFaturado = useMemo(
    () => filteredRows.reduce((acc, r) => acc + r.valorFaturado, 0),
    [filteredRows],
  )

  const totalExcedentes = useMemo(
    () => filteredRows.reduce((acc, r) => acc + r.excedentes, 0),
    [filteredRows],
  )

  const porExcedentesProduto = useMemo(() => {
    const map = new Map<string, number>()
    for (const r of filteredRows) {
      const key = r.produtoConsumidoExcedente || 'Sem produto excedente'
      map.set(key, (map.get(key) ?? 0) + r.excedentes)
    }

    const data = Array.from(map.entries(), ([produto, valor]) => ({
      produto,
      valor,
    }))

    data.sort((a, b) => b.valor - a.valor)
    return data
  }, [filteredRows])

  const extrasPorHospedeTop = useMemo(() => {
    const map = new Map<string, number>()
    for (const r of filteredRows) {
      const key = r.hospede || 'Sem hóspede'
      map.set(key, (map.get(key) ?? 0) + r.extras)
    }

    const data = Array.from(map.entries(), ([hospede, valor]) => ({
      hospede,
      valor,
    }))

    data.sort((a, b) => b.valor - a.valor)
    return data.slice(0, 10)
  }, [filteredRows])

  const uniqueHotels = useMemo(
    () =>
      Array.from(new Set(rows.map((r) => r.hotel).filter(Boolean))).sort(
        (a, b) => a.localeCompare(b),
      ),
    [rows],
  )
  const uniqueCidades = useMemo(
    () =>
      Array.from(new Set(rows.map((r) => r.cidade).filter(Boolean))).sort(
        (a, b) => a.localeCompare(b),
      ),
    [rows],
  )
  const uniqueCentroCusto = useMemo(
    () =>
      Array.from(
        new Set(rows.map((r) => r.centroCusto).filter(Boolean)),
      ).sort((a, b) => a.localeCompare(b)),
    [rows],
  )
  const uniqueProdutos = useMemo(
    () =>
      Array.from(
        new Set(rows.map((r) => r.produtoConsumido).filter(Boolean)),
      ).sort((a, b) => a.localeCompare(b)),
    [rows],
  )

  const uniqueHospedes = useMemo(
    () =>
      Array.from(new Set(rows.map((r) => r.hospede).filter(Boolean))).sort(
        (a, b) => a.localeCompare(b),
      ),
    [rows],
  )

  const exportRef = useRef<HTMLDivElement | null>(null)
  const donutRef = useRef<HTMLDivElement | null>(null)
  const extrasChartRef = useRef<HTMLDivElement | null>(null)
  const kpiRef = useRef<HTMLElement | null>(null)

  async function handleExportPdf() {
    if (!exportRef.current) return

    try {
      setExportingPdf(true)
      // Garante que o layout "export-mode" seja aplicado antes do screenshot
      await new Promise((r) => setTimeout(r, 60))

      const pdf = new jsPDF('l', 'mm', 'a4')
      const pageWidth = pdf.internal.pageSize.getWidth()
      const margin = 10
      let y = margin

      pdf.setFontSize(16)
      pdf.setTextColor('#111827')
      pdf.text('RELATÓRIO BTB BVA', margin, y)
      y += 8
      pdf.setFontSize(10)
      pdf.setTextColor('#374151')
      const filtroTexto = [
        filters.hotel ? `Hotel: ${filters.hotel}` : null,
        filters.cidade ? `Cidade: ${filters.cidade}` : null,
        filters.centroCusto ? `Centro de custo: ${filters.centroCusto}` : null,
        filters.produtoConsumido
          ? `Produto Consumido: ${filters.produtoConsumido}`
          : null,
        filters.hospede ? `Hóspede: ${filters.hospede}` : null,
        filters.dataInicio || filters.dataFim
          ? `Período: ${filters.dataInicio || '...'} até ${
              filters.dataFim || '...'
            }`
          : null,
      ]
        .filter(Boolean)
        .join(' | ')
      pdf.text(filtroTexto || 'Sem filtros', margin, y)
      y += 10

      const captureToPng = async (
        ref: React.RefObject<HTMLElement | null>,
      ) => {
        if (!ref.current) return null
        const canvas = await html2canvas(ref.current, {
          scale: 2.2,
          useCORS: true,
          backgroundColor: '#ffffff',
          allowTaint: true,
        })
        return {
          imgData: canvas.toDataURL('image/png'),
          width: canvas.width,
          height: canvas.height,
        }
      }

      const donutImg = await captureToPng(donutRef)
      const extrasImg = await captureToPng(extrasChartRef)
      const kpiImg = await captureToPng(kpiRef)

      // Área para gráficos (lado a lado)
      const availableWidth = pageWidth - margin * 2
      if (kpiImg) {
        const kpiDisplayWidth = availableWidth
        const kpiDisplayHeight =
          (kpiImg.height * kpiDisplayWidth) / kpiImg.width
        pdf.addImage(
          kpiImg.imgData,
          'PNG',
          margin,
          y,
          kpiDisplayWidth,
          kpiDisplayHeight,
        )
        y += kpiDisplayHeight + 8
      }
      const halfWidth = availableWidth / 2
      const chartDisplayWidth = halfWidth - 2
      const donutDisplayHeight = donutImg
        ? (donutImg.height * chartDisplayWidth) / donutImg.width
        : 0
      const extrasDisplayHeight = extrasImg
        ? (extrasImg.height * chartDisplayWidth) / extrasImg.width
        : 0
      const chartMaxHeight = Math.max(donutDisplayHeight, extrasDisplayHeight)

      if (donutImg) {
        pdf.addImage(
          donutImg.imgData,
          'PNG',
          margin,
          y,
          chartDisplayWidth,
          donutDisplayHeight,
        )
      }
      if (extrasImg) {
        pdf.addImage(
          extrasImg.imgData,
          'PNG',
          margin + halfWidth,
          y,
          chartDisplayWidth,
          extrasDisplayHeight,
        )
      }
      y += chartMaxHeight + 8

      // Tabela (nítida com autoTable)
      const exportRows = filteredRows.slice(0, 200).map((r) => ({
        dataTransacao: formatDateLabel(r.dataTransacao),
        hotel: r.hotel,
        cidade: r.cidade,
        centroCusto: r.centroCusto,
        hospede: r.hospede,
        valorFaturado: r.valorFaturado.toLocaleString('pt-BR', {
          style: 'currency',
          currency: 'BRL',
        }),
        valorPagamento: r.valorPagamento.toLocaleString('pt-BR', {
          style: 'currency',
          currency: 'BRL',
        }),
        produtoConsumido: r.produtoConsumido,
        checkIn: formatDateLabel(r.checkIn),
        checkOut: formatDateLabel(r.checkOut),
      }))

      autoTable(pdf, {
        startY: y,
        margin: { left: margin, right: margin },
        head: [
          [
            'Data transação',
            'Hotel',
            'Cidade',
            'Centro de custo',
            'Hóspede',
            'Valor faturado',
            'Valor pagamento',
            'Produto consumido',
            'Check-in',
            'Check-out',
          ],
        ],
        body: exportRows.map((r) => [
          r.dataTransacao,
          r.hotel,
          r.cidade,
          r.centroCusto,
          r.hospede,
          r.valorFaturado,
          r.valorPagamento,
          r.produtoConsumido,
          r.checkIn,
          r.checkOut,
        ]),
        theme: 'grid',
        styles: {
          fontSize: 7,
          cellPadding: 2,
          overflow: 'linebreak',
        },
        headStyles: {
          fillColor: [243, 244, 246],
          textColor: [17, 24, 39],
          fontStyle: 'bold',
          fontSize: 7,
        },
        alternateRowStyles: {
          fillColor: [248, 250, 252],
        },
        columnStyles: {
          0: { cellWidth: 30 },
          1: { cellWidth: 28 },
          2: { cellWidth: 26 },
          3: { cellWidth: 32 },
          4: { cellWidth: 28 },
          5: { cellWidth: 26, halign: 'right' },
          6: { cellWidth: 26, halign: 'right' },
          7: { cellWidth: 30 },
          8: { cellWidth: 22 },
          9: { cellWidth: 22 },
        },
      })

      pdf.save('bi-viagens.pdf')
    } finally {
      setExportingPdf(false)
    }
  }

  return (
    <div
      className={`app ${exportingPdf ? 'export-mode' : ''}`}
      ref={exportRef}
    >
      <header className="app-header">
        <div>
          <h1>RELATÓRIO BTB BVA</h1>
          <p>Faça upload do Excel e explore os dados com filtros.</p>
        </div>
        <div className="app-header-actions">
          <button
            type="button"
            className="button-primary"
            onClick={handleExportPdf}
            disabled={!rows.length || exportingPdf}
          >
            {exportingPdf ? 'Gerando PDF...' : 'Gerar PDF do BI'}
          </button>
          <input
            type="file"
            accept=".xlsx,.xls"
            onChange={handleFileChange}
          />
        </div>
      </header>

      {error && <div className="alert error">{error}</div>}

      {!rows.length && !error && (
        <div className="alert info">
          Importe um arquivo Excel com as colunas esperadas para começar:
          <strong> Data transação, Valor faturado, Valor pagamento, Hotel, Cidade, Centro de custo, Produto Consumido, Check-in, Check-out...</strong>
        </div>
      )}

      {rows.length > 0 && (
        <>
          <section className="filters-card">
            <h2>Filtros</h2>
            <div className="filters-grid">
              <div className="filter-field">
                <label>Hotel</label>
                <select
                  value={filters.hotel}
                  onChange={(e) => updateFilter('hotel', e.target.value)}
                >
                  <option value="">Todos</option>
                  {uniqueHotels.map((h) => (
                    <option key={h} value={h}>
                      {h}
                    </option>
                  ))}
                </select>
              </div>

              <div className="filter-field">
                <label>Cidade</label>
                <select
                  value={filters.cidade}
                  onChange={(e) => updateFilter('cidade', e.target.value)}
                >
                  <option value="">Todas</option>
                  {uniqueCidades.map((c) => (
                    <option key={c} value={c}>
                      {c}
                    </option>
                  ))}
                </select>
              </div>

              <div className="filter-field">
                <label>Centro de custo</label>
                <select
                  value={filters.centroCusto}
                  onChange={(e) =>
                    updateFilter('centroCusto', e.target.value)
                  }
                >
                  <option value="">Todos</option>
                  {uniqueCentroCusto.map((c) => (
                    <option key={c} value={c}>
                      {c}
                    </option>
                  ))}
                </select>
              </div>

              <div className="filter-field">
                <label>Produto consumido</label>
                <select
                  value={filters.produtoConsumido}
                  onChange={(e) =>
                    updateFilter('produtoConsumido', e.target.value)
                  }
                >
                  <option value="">Todos</option>
                  {uniqueProdutos.map((p) => (
                    <option key={p} value={p}>
                      {p}
                    </option>
                  ))}
                </select>
              </div>

              <div className="filter-field">
                <label>Hóspede</label>
                <select
                  value={filters.hospede}
                  onChange={(e) => updateFilter('hospede', e.target.value)}
                >
                  <option value="">Todos</option>
                  {uniqueHospedes.map((h) => (
                    <option key={h} value={h}>
                      {h}
                    </option>
                  ))}
                </select>
              </div>

              <div className="filter-field">
                <label>Data transação (início)</label>
                <input
                  type="date"
                  value={filters.dataInicio}
                  onChange={(e) => updateFilter('dataInicio', e.target.value)}
                />
              </div>

              <div className="filter-field">
                <label>Data transação (fim)</label>
                <input
                  type="date"
                  value={filters.dataFim}
                  onChange={(e) => updateFilter('dataFim', e.target.value)}
                />
              </div>
            </div>
          </section>

          <section className="kpi-grid" ref={kpiRef}>
            <div className="kpi-card">
              <span className="kpi-label">Valor faturado</span>
              <span className="kpi-value">
                {totalValorFaturado.toLocaleString('pt-BR', {
                  style: 'currency',
                  currency: 'BRL',
                })}
              </span>
            </div>
            <div className="kpi-card">
              <span className="kpi-label">Qtde reservas</span>
              <span className="kpi-value">{filteredRows.length}</span>
            </div>
          </section>

          <section className="charts-grid">
            <div className="chart-card">
              <h2>Total de Excedentes por Produto (com %)</h2>
              <p className="chart-subtitle">
                Referente aos <strong>Excedentes</strong> (coluna{' '}
                <strong>Excedentes</strong>) agrupados por{' '}
                <strong>Produto Consumido Excedente</strong>.
              </p>
              <div className="donut-wrap" ref={donutRef}>
                <div className="donut-center">
                  <div className="donut-center-label">Total</div>
                  <div className="donut-center-value">
                    {totalExcedentes.toLocaleString('pt-BR', {
                      style: 'currency',
                      currency: 'BRL',
                    })}
                  </div>
                </div>

                <ResponsiveContainer width="100%" height={280}>
                  <PieChart>
                    <Tooltip
                      formatter={(value: any, name: any) => {
                        const raw = Array.isArray(value) && value.length ? value[0] : value
                        const v = typeof raw === 'number' ? raw : Number(raw ?? 0)
                        const percent = totalExcedentes
                          ? (v / totalExcedentes) * 100
                          : 0
                        return [
                          v.toLocaleString('pt-BR', {
                            style: 'currency',
                            currency: 'BRL',
                          }),
                          `${String(name)} (${percent.toFixed(1)}%)`,
                        ]
                      }}
                    />
                    <Legend
                      layout="vertical"
                      align="right"
                      verticalAlign="middle"
                      iconType="circle"
                      wrapperStyle={{ color: '#fff' }}
                      formatter={(value: any) => String(value)}
                    />
                    <Pie
                      data={porExcedentesProduto}
                      dataKey="valor"
                      nameKey="produto"
                      innerRadius={60}
                      outerRadius={105}
                      paddingAngle={2}
                      isAnimationActive={false}
                      labelLine={false}
                      label={(entry: any) => {
                        const v = Number(entry?.valor ?? 0)
                        const percent = totalExcedentes ? v / totalExcedentes : 0
                        if (!totalExcedentes || percent < 0.03) return ''
                        return `${(percent * 100).toFixed(1)}%`
                      }}
                    >
                      {porExcedentesProduto.map((_, i) => (
                        <Cell
                          key={`cell-exced-${i}`}
                          fill={[
                            '#2563eb',
                            '#16a34a',
                            '#7c3aed',
                            '#f97316',
                            '#0ea5e9',
                            '#f43f5e',
                            '#22c55e',
                            '#a855f7',
                            '#64748b',
                            '#eab308',
                          ][i % 10]}
                        />
                      ))}
                    </Pie>
                  </PieChart>
                </ResponsiveContainer>
              </div>
            </div>

            <div className="chart-card" ref={extrasChartRef}>
              <h2>Extras por Hóspede (top 10)</h2>
              <ResponsiveContainer width="100%" height={280}>
                <BarChart data={extrasPorHospedeTop}>
                  <CartesianGrid strokeDasharray="3 3" />
                  <XAxis
                    dataKey="hospede"
                    interval={0}
                    tick={{ fontSize: 11 }}
                    angle={-25}
                    textAnchor="end"
                    height={80}
                  />
                  <YAxis
                    tickFormatter={(v) =>
                      v.toLocaleString('pt-BR', {
                        style: 'currency',
                        currency: 'BRL',
                      })
                    }
                  />
                  <Tooltip
                    formatter={(value: any) => {
                      const raw = Array.isArray(value) && value.length ? value[0] : value
                      const v = typeof raw === 'number' ? raw : Number(raw ?? 0)
                      return v.toLocaleString('pt-BR', {
                        style: 'currency',
                        currency: 'BRL',
                      })
                    }}
                  />
                  <Legend />
                  <Bar dataKey="valor" name="Extras" fill="#f97316" />
                </BarChart>
              </ResponsiveContainer>
              {extrasPorHospedeTop.length > 0 &&
                extrasPorHospedeTop.length === 10 && (
                  <p className="table-hint">
                    Mostrando top 10 para não lotar o gráfico.
                  </p>
                )}
            </div>
          </section>

          <section className="table-card">
            <h2>Detalhamento das reservas</h2>
            <div className="table-wrapper">
              <table>
                <thead>
                  <tr>
                    <th className="col-date">Data transação</th>
                    <th className="col-text col-hotel">Hotel</th>
                    <th className="col-text col-cidade">Cidade</th>
                    <th className="col-text col-centro">Centro de custo</th>
                    <th className="col-text col-hospede">Hóspede</th>
                    <th className="col-num">Valor faturado</th>
                    <th className="col-num">Valor pagamento</th>
                    <th className="col-text col-produto">Produto consumido</th>
                    <th className="col-date">Check-in</th>
                    <th className="col-date">Check-out</th>
                  </tr>
                </thead>
                <tbody>
                  {filteredRows.slice(0, 200).map((row, index) => (
                    <tr key={index}>
                      <td className="col-date">{formatDateLabel(row.dataTransacao)}</td>
                      <td
                        className="col-text col-hotel cell-ellipsis"
                        title={row.hotel}
                      >
                        {row.hotel}
                      </td>
                      <td
                        className="col-text col-cidade cell-ellipsis"
                        title={row.cidade}
                      >
                        {row.cidade}
                      </td>
                      <td
                        className="col-text col-centro cell-ellipsis"
                        title={row.centroCusto}
                      >
                        {row.centroCusto}
                      </td>
                      <td
                        className="col-text col-hospede cell-ellipsis"
                        title={row.hospede}
                      >
                        {row.hospede}
                      </td>
                      <td className="col-num">
                        {row.valorFaturado.toLocaleString('pt-BR', {
                          style: 'currency',
                          currency: 'BRL',
                        })}
                      </td>
                      <td className="col-num">
                        {row.valorPagamento.toLocaleString('pt-BR', {
                          style: 'currency',
                          currency: 'BRL',
                        })}
                      </td>
                      <td
                        className="col-text col-produto cell-ellipsis"
                        title={row.produtoConsumido}
                      >
                        {row.produtoConsumido}
                      </td>
                      <td className="col-date">{formatDateLabel(row.checkIn)}</td>
                      <td className="col-date">{formatDateLabel(row.checkOut)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            {filteredRows.length > 200 && (
              <p className="table-hint">
                Mostrando apenas as 200 primeiras linhas filtradas para manter a
                performance.
              </p>
            )}
          </section>
        </>
      )}
    </div>
  )
}

export default App
