import { useMemo, useRef, useState } from 'react'
import * as XLSX from 'xlsx'
import {
  buildExportRows,
  calcSummary,
  detectMissingColumns,
  formatMoney,
  formatPercent,
  groupWbRows,
  recalcArticle,
  round2
} from './utils/wbCalculator.js'

const SORT_LABELS = {
  article: 'Артикул',
  name: 'Название',
  saleQty: 'Продано шт.',
  salesPay: 'Продажи',
  logistics: 'Логистика',
  returns: 'Возврат',
  storage: 'Хранение',
  holding: 'Удержание',
  penalty: 'Штраф',
  acceptance: 'Приёмка',
  wbExpenses: 'Расходы WB',
  costPerItem: 'Себестоимость / шт.',
  totalCost: 'Себестоимость всего',
  profit: 'Прибыль',
  margin: 'Маржа'
}

const numberSortKeys = new Set([
  'saleQty',
  'salesPay',
  'logistics',
  'returns',
  'storage',
  'holding',
  'penalty',
  'acceptance',
  'wbExpenses',
  'costPerItem',
  'totalCost',
  'profit',
  'margin',
  'rowsCount'
])

function App() {
  const fileInputRef = useRef(null)
  const [articles, setArticles] = useState([])
  const [unknownReasons, setUnknownReasons] = useState([])
  const [fileMeta, setFileMeta] = useState(null)
  const [status, setStatus] = useState({ type: 'idle', text: '' })
  const [search, setSearch] = useState('')
  const [sort, setSort] = useState({ key: 'salesPay', direction: 'desc' })
  const [bulkCost, setBulkCost] = useState('')
  const [isReading, setIsReading] = useState(false)

  const filteredArticles = useMemo(() => {
    const query = search.trim().toLowerCase()

    const filtered = query
      ? articles.filter((item) => {
          return (
            item.article.toLowerCase().includes(query) ||
            item.name.toLowerCase().includes(query) ||
            item.nmCode.toLowerCase().includes(query) ||
            item.barcode.toLowerCase().includes(query)
          )
        })
      : [...articles]

    filtered.sort((a, b) => {
      const direction = sort.direction === 'asc' ? 1 : -1

      if (numberSortKeys.has(sort.key)) {
        return ((Number(a[sort.key]) || 0) - (Number(b[sort.key]) || 0)) * direction
      }

      return String(a[sort.key] || '').localeCompare(String(b[sort.key] || ''), 'ru') * direction
    })

    return filtered
  }, [articles, search, sort])

  const summary = useMemo(() => calcSummary(articles), [articles])

  async function handleFileChange(event) {
    const file = event.target.files?.[0]
    if (!file) return

    setIsReading(true)
    setStatus({ type: 'info', text: 'Читаю Excel и группирую строки по артикулу поставщика...' })

    try {
      const buffer = await file.arrayBuffer()
      const workbook = XLSX.read(buffer, { type: 'array', cellDates: true })
      const sheetName = workbook.SheetNames[0]
      const sheet = workbook.Sheets[sheetName]
      const jsonRows = XLSX.utils.sheet_to_json(sheet, { defval: null, raw: false })

      if (!jsonRows.length) {
        throw new Error('В Excel нет строк для расчёта.')
      }

      const missingColumns = detectMissingColumns(jsonRows)
      if (missingColumns.length) {
        throw new Error(`Не найдены нужные колонки: ${missingColumns.join(', ')}`)
      }

      const result = groupWbRows(jsonRows)

      setArticles(result.articles)
      setUnknownReasons(result.unknownReasons)
      setFileMeta({
        name: file.name,
        size: file.size,
        sheetName,
        rows: jsonRows.length,
        articles: result.articles.length
      })
      setSearch('')
      setBulkCost('')
      setSort({ key: 'salesPay', direction: 'desc' })
      setStatus({
        type: 'success',
        text: `Готово: ${jsonRows.length} строк, ${result.articles.length} артикулов.`
      })
    } catch (error) {
      setArticles([])
      setUnknownReasons([])
      setFileMeta(null)
      setStatus({ type: 'error', text: error.message || 'Ошибка чтения Excel.' })
    } finally {
      setIsReading(false)
    }
  }

  function changeSort(key) {
    setSort((current) => {
      if (current.key === key) {
        return { key, direction: current.direction === 'asc' ? 'desc' : 'asc' }
      }
      return { key, direction: numberSortKeys.has(key) ? 'desc' : 'asc' }
    })
  }

  function updateCost(article, value) {
    const numericValue = value === '' ? 0 : Number(value)

    setArticles((current) =>
      current.map((item) => {
        if (item.article !== article) return item
        return recalcArticle({ ...item, costPerItem: Number.isFinite(numericValue) ? numericValue : 0 })
      })
    )
  }

  function applyBulkCostToFiltered() {
    const value = Number(bulkCost)
    if (!Number.isFinite(value) || value < 0) {
      setStatus({ type: 'error', text: 'Введи себестоимость числом, например 250.' })
      return
    }

    const visibleArticles = new Set(filteredArticles.map((item) => item.article))

    setArticles((current) =>
      current.map((item) => {
        if (!visibleArticles.has(item.article)) return item
        return recalcArticle({ ...item, costPerItem: value })
      })
    )

    setStatus({
      type: 'success',
      text: `Себестоимость ${formatMoney(value)} применена к видимым артикулам: ${visibleArticles.size}.`
    })
  }

  function clearCosts() {
    setArticles((current) => current.map((item) => recalcArticle({ ...item, costPerItem: 0 })))
    setBulkCost('')
    setStatus({ type: 'success', text: 'Себестоимость очищена. Данные Excel не изменены.' })
  }

  function resetApp() {
    setArticles([])
    setUnknownReasons([])
    setFileMeta(null)
    setSearch('')
    setBulkCost('')
    setStatus({ type: 'idle', text: '' })
    if (fileInputRef.current) fileInputRef.current.value = ''
  }

  function downloadExcel() {
    const exportRows = buildExportRows(articles)
    const ws = XLSX.utils.json_to_sheet(exportRows)
    const wb = XLSX.utils.book_new()

    const columnWidths = Object.keys(exportRows[0] || {}).map((key) => ({
      wch: Math.max(14, Math.min(42, key.length + 4))
    }))
    ws['!cols'] = columnWidths

    XLSX.utils.book_append_sheet(wb, ws, 'WB прибыль')
    XLSX.writeFile(wb, 'wb_profit_result.xlsx')
  }

  return (
    <main className="app-shell">
      <section className="hero-card">
        <div>
          <p className="eyebrow">Wildberries Profit Calculator</p>
          <h1>Расчёт прибыли WB по Excel</h1>
          <p className="hero-text">
            Загрузи отчёт реализации WB. Приложение группирует данные по артикулу поставщика,
            считает приход, расходы WB и чистую прибыль. Всё работает только в браузере: без
            backend, базы данных, localStorage и кеширования.
          </p>
          <div className="hero-badges">
            <span>React + Vite</span>
            <span>Без сервера</span>
            <span>Без сохранения</span>
            <span>Excel в браузере</span>
          </div>
        </div>
      </section>

      <section className="card upload-card">
        <div className="upload-area">
          <div>
            <h2>1. Загрузка отчёта</h2>
            <p>
              Выбери Excel-файл WB формата .xlsx или .xls. После перезагрузки страницы файл и
              себестоимости исчезают — приложение ничего не запоминает.
            </p>
          </div>

          <label className="file-button">
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls"
              onChange={handleFileChange}
              disabled={isReading}
            />
            <span>{isReading ? 'Читаю файл...' : 'Выбрать Excel'}</span>
          </label>
        </div>

        <div className="logic-box">
          <strong>Текущая логика:</strong>
          <span>Приход = «Обоснование для оплаты» содержит «Продажа».</span>
          <span>Расходы = Логистика, Возврат, Удержание, Штраф, Хранение, Приёмка.</span>
          <span>Сумма продажи/возврата берётся из «К перечислению Продавцу за реализованный Товар».</span>
        </div>

        {status.text && <div className={`status ${status.type}`}>{status.text}</div>}

        {fileMeta && (
          <div className="file-meta">
            <div>
              <span>Файл</span>
              <strong>{fileMeta.name}</strong>
            </div>
            <div>
              <span>Лист</span>
              <strong>{fileMeta.sheetName}</strong>
            </div>
            <div>
              <span>Строк</span>
              <strong>{formatMoney(fileMeta.rows)}</strong>
            </div>
            <div>
              <span>Артикулов</span>
              <strong>{formatMoney(fileMeta.articles)}</strong>
            </div>
          </div>
        )}
      </section>

      {articles.length > 0 && (
        <>
          <section className="summary-grid">
            <Metric label="Продажи к перечислению" value={formatMoney(summary.salesPay)} tone="good" />
            <Metric label="Расходы WB" value={formatMoney(summary.wbExpenses)} tone="bad" />
            <Metric label="Себестоимость" value={formatMoney(summary.totalCost)} tone="warn" />
            <Metric label="Чистая прибыль" value={formatMoney(summary.profit)} tone={summary.profit >= 0 ? 'good' : 'bad'} />
            <Metric label="Продано шт." value={formatMoney(summary.saleQty)} />
            <Metric label="Артикулов" value={formatMoney(articles.length)} />
          </section>

          <section className="card controls-card">
            <div className="controls-row">
              <div className="search-wrap">
                <label>Поиск</label>
                <input
                  value={search}
                  onChange={(event) => setSearch(event.target.value)}
                  placeholder="Артикул, название, баркод, код номенклатуры..."
                />
              </div>

              <div className="bulk-cost-wrap">
                <label>Себестоимость для видимых</label>
                <input
                  type="number"
                  min="0"
                  step="0.01"
                  value={bulkCost}
                  onChange={(event) => setBulkCost(event.target.value)}
                  placeholder="Напр. 250"
                />
                <button type="button" onClick={applyBulkCostToFiltered}>Применить</button>
              </div>

              <div className="actions-wrap">
                <button type="button" className="secondary" onClick={clearCosts}>Очистить себестоимость</button>
                <button type="button" className="secondary" onClick={resetApp}>Сбросить файл</button>
                <button type="button" onClick={downloadExcel}>Скачать Excel</button>
              </div>
            </div>
          </section>

          {unknownReasons.length > 0 && (
            <section className="card warning-card">
              <h3>Нераспознанные обоснования</h3>
              <p>
                Эти строки не попали в основные категории, кроме случаев где сумма была отрицательной
                — тогда она ушла в «Прочие расходы». Позже можно добавить новые правила.
              </p>
              <div className="reason-list">
                {unknownReasons.slice(0, 10).map((item) => (
                  <span key={item.reason}>{item.reason}: {item.count}</span>
                ))}
              </div>
            </section>
          )}

          <section className="card table-card">
            <div className="table-header">
              <div>
                <h2>2. Итог по артикулу поставщика</h2>
                <p>Показано: {formatMoney(filteredArticles.length)} из {formatMoney(articles.length)}</p>
              </div>
            </div>

            <div className="table-wrap">
              <table>
                <thead>
                  <tr>
                    <SortableTh sort={sort} column="article" onSort={changeSort}>Артикул поставщика</SortableTh>
                    <SortableTh sort={sort} column="name" onSort={changeSort}>Название</SortableTh>
                    <SortableTh sort={sort} column="saleQty" onSort={changeSort} align="right">Продано шт.</SortableTh>
                    <SortableTh sort={sort} column="salesPay" onSort={changeSort} align="right">Продажа к перечислению</SortableTh>
                    <SortableTh sort={sort} column="logistics" onSort={changeSort} align="right">Логистика</SortableTh>
                    <SortableTh sort={sort} column="returns" onSort={changeSort} align="right">Возврат</SortableTh>
                    <SortableTh sort={sort} column="storage" onSort={changeSort} align="right">Хранение</SortableTh>
                    <SortableTh sort={sort} column="holding" onSort={changeSort} align="right">Удержание</SortableTh>
                    <SortableTh sort={sort} column="penalty" onSort={changeSort} align="right">Штраф</SortableTh>
                    <SortableTh sort={sort} column="acceptance" onSort={changeSort} align="right">Приёмка</SortableTh>
                    <SortableTh sort={sort} column="wbExpenses" onSort={changeSort} align="right">Все расходы WB</SortableTh>
                    <SortableTh sort={sort} column="costPerItem" onSort={changeSort} align="right">Себестоимость / шт.</SortableTh>
                    <SortableTh sort={sort} column="totalCost" onSort={changeSort} align="right">Себестоимость всего</SortableTh>
                    <SortableTh sort={sort} column="profit" onSort={changeSort} align="right">Чистая прибыль</SortableTh>
                    <SortableTh sort={sort} column="margin" onSort={changeSort} align="right">Маржа</SortableTh>
                  </tr>
                </thead>
                <tbody>
                  {filteredArticles.map((item) => (
                    <tr key={item.article}>
                      <td className="sticky-col"><span className="article-pill">{item.article}</span></td>
                      <td>
                        <div className="product-title">{item.name || '—'}</div>
                        <div className="product-subtitle">
                          {item.nmCode ? `Код: ${item.nmCode}` : ''}
                          {item.barcode ? ` · Баркод: ${item.barcode}` : ''}
                        </div>
                      </td>
                      <MoneyTd value={item.saleQty} />
                      <MoneyTd value={item.salesPay} strong />
                      <MoneyTd value={item.logistics} expense />
                      <MoneyTd value={item.returns} expense />
                      <MoneyTd value={item.storage} expense />
                      <MoneyTd value={item.holding} expense />
                      <MoneyTd value={item.penalty} expense />
                      <MoneyTd value={item.acceptance} expense />
                      <MoneyTd value={item.wbExpenses} expense strong />
                      <td className="num">
                        <input
                          className="cost-input"
                          type="number"
                          min="0"
                          step="0.01"
                          value={item.costPerItem || ''}
                          onChange={(event) => updateCost(item.article, event.target.value)}
                          placeholder="0"
                        />
                      </td>
                      <MoneyTd value={item.totalCost} expense />
                      <td className={`num profit ${item.profit >= 0 ? 'positive' : 'negative'}`}>
                        {formatMoney(item.profit)}
                      </td>
                      <td className={`num profit ${item.margin >= 0 ? 'positive' : 'negative'}`}>
                        {formatPercent(item.margin)}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        </>
      )}
    </main>
  )
}

function Metric({ label, value, tone = 'neutral' }) {
  return (
    <div className={`metric-card ${tone}`}>
      <span>{label}</span>
      <strong>{value}</strong>
    </div>
  )
}

function SortableTh({ children, sort, column, onSort, align = 'left' }) {
  const active = sort.key === column
  const arrow = active ? (sort.direction === 'asc' ? '↑' : '↓') : ''

  return (
    <th className={align === 'right' ? 'num' : ''}>
      <button type="button" className="sort-button" onClick={() => onSort(column)} title={`Сортировать: ${SORT_LABELS[column] || column}`}>
        {children} <span>{arrow}</span>
      </button>
    </th>
  )
}

function MoneyTd({ value, strong = false, expense = false }) {
  return (
    <td className={`num ${strong ? 'strong' : ''} ${expense && value > 0 ? 'expense' : ''}`}>
      {formatMoney(value)}
    </td>
  )
}

export default App
