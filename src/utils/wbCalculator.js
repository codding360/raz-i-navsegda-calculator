export const WB_COLUMNS = {
  article: 'Артикул поставщика',
  nmCode: 'Код номенклатуры',
  name: 'Название',
  barcode: 'Баркод',
  subject: 'Предмет',
  reason: 'Обоснование для оплаты',
  docType: 'Тип документа',
  qty: 'Кол-во',
  sellerPay: 'К перечислению Продавцу за реализованный Товар',
  retailPrice: 'Цена розничная',
  wbRealized: 'Вайлдберриз реализовал Товар (Пр)',
  delivery: 'Услуги по доставке товара покупателю',
  penalty: 'Общая сумма штрафов',
  storage: 'Хранение',
  hold: 'Удержания',
  acceptance: 'Операции на приемке'
}

export const REQUIRED_COLUMNS = [
  WB_COLUMNS.article,
  WB_COLUMNS.reason,
  WB_COLUMNS.sellerPay
]

export function normalizeText(value) {
  return String(value ?? '').trim()
}

export function normalizeReason(value) {
  return normalizeText(value).toLowerCase().replace(/ё/g, 'е')
}

export function toNumber(value) {
  if (value === null || value === undefined || value === '') return 0
  if (typeof value === 'number') return Number.isFinite(value) ? value : 0

  const cleaned = String(value)
    .replace(/\s/g, '')
    .replace(',', '.')
    .replace(/[^\d.-]/g, '')

  const parsed = Number(cleaned)
  return Number.isFinite(parsed) ? parsed : 0
}

export function absNumber(value) {
  return Math.abs(toNumber(value))
}

export function round2(value) {
  return Math.round((Number(value) || 0) * 100) / 100
}

export function formatMoney(value) {
  return new Intl.NumberFormat('ru-RU', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 2
  }).format(Number(value) || 0)
}

export function formatPercent(value) {
  return `${new Intl.NumberFormat('ru-RU', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 1
  }).format(Number.isFinite(value) ? value : 0)}%`
}

export function detectMissingColumns(rows) {
  const firstRow = rows?.[0] || {}
  return REQUIRED_COLUMNS.filter((columnName) => !(columnName in firstRow))
}

function emptyArticle(article, row) {
  return {
    id: article,
    article,
    nmCode: normalizeText(row[WB_COLUMNS.nmCode]),
    name: normalizeText(row[WB_COLUMNS.name]),
    barcode: normalizeText(row[WB_COLUMNS.barcode]),
    subject: normalizeText(row[WB_COLUMNS.subject]),

    saleQty: 0,
    salesPay: 0,
    retailSales: 0,
    wbRealized: 0,

    logistics: 0,
    returns: 0,
    storage: 0,
    holding: 0,
    penalty: 0,
    acceptance: 0,
    otherExpenses: 0,

    costPerItem: 0,
    totalCost: 0,
    profit: 0,
    margin: 0,

    rowsCount: 0,
    saleRows: 0,
    returnRows: 0,
    logisticsRows: 0
  }
}

export function recalcArticle(item) {
  const wbExpenses =
    item.logistics +
    item.returns +
    item.storage +
    item.holding +
    item.penalty +
    item.acceptance +
    item.otherExpenses

  item.totalCost = (Number(item.costPerItem) || 0) * item.saleQty
  item.profit = item.salesPay - wbExpenses - item.totalCost
  item.margin = item.salesPay ? (item.profit / item.salesPay) * 100 : 0
  item.wbExpenses = wbExpenses

  return item
}

export function groupWbRows(rows) {
  const grouped = new Map()
  const unknownReasons = new Map()

  for (const row of rows) {
    const article = normalizeText(row[WB_COLUMNS.article]) || 'Без артикула'
    const reasonRaw = normalizeText(row[WB_COLUMNS.reason])
    const reason = normalizeReason(reasonRaw)

    if (!grouped.has(article)) {
      grouped.set(article, emptyArticle(article, row))
    }

    const item = grouped.get(article)
    item.rowsCount += 1

    if (!item.name && normalizeText(row[WB_COLUMNS.name])) {
      item.name = normalizeText(row[WB_COLUMNS.name])
    }

    if (!item.nmCode && normalizeText(row[WB_COLUMNS.nmCode])) {
      item.nmCode = normalizeText(row[WB_COLUMNS.nmCode])
    }

    if (!item.barcode && normalizeText(row[WB_COLUMNS.barcode])) {
      item.barcode = normalizeText(row[WB_COLUMNS.barcode])
    }

    const sellerPay = toNumber(row[WB_COLUMNS.sellerPay])
    const qty = toNumber(row[WB_COLUMNS.qty])

    const isSale = reason.includes('продажа') && !reason.includes('возврат')
    const isLogistics = reason.includes('логистика')
    const isReturn = reason.includes('возврат')
    const isStorage = reason.includes('хранение')
    const isHolding = reason.includes('удерж')
    const isPenalty = reason.includes('штраф')
    const isAcceptance = reason.includes('прием') || reason.includes('приём')

    if (isSale) {
      item.salesPay += sellerPay
      item.saleQty += qty
      item.retailSales += toNumber(row[WB_COLUMNS.retailPrice])
      item.wbRealized += toNumber(row[WB_COLUMNS.wbRealized])
      item.saleRows += 1
    }

    if (isLogistics) {
      const deliveryValue = absNumber(row[WB_COLUMNS.delivery])
      item.logistics += deliveryValue || Math.abs(sellerPay)
      item.logisticsRows += 1
    }

    if (isReturn) {
      item.returns += Math.abs(sellerPay)
      item.returnRows += 1
    }

    const storageValue = absNumber(row[WB_COLUMNS.storage])
    const holdingValue = absNumber(row[WB_COLUMNS.hold])
    const penaltyValue = absNumber(row[WB_COLUMNS.penalty])
    const acceptanceValue = absNumber(row[WB_COLUMNS.acceptance])

    if (storageValue) item.storage += storageValue
    else if (isStorage) item.storage += Math.abs(sellerPay)

    if (holdingValue) item.holding += holdingValue
    else if (isHolding) item.holding += Math.abs(sellerPay)

    if (penaltyValue) item.penalty += penaltyValue
    else if (isPenalty) item.penalty += Math.abs(sellerPay)

    if (acceptanceValue) item.acceptance += acceptanceValue
    else if (isAcceptance) item.acceptance += Math.abs(sellerPay)

    const knownReason =
      isSale ||
      isLogistics ||
      isReturn ||
      isStorage ||
      isHolding ||
      isPenalty ||
      isAcceptance

    if (!knownReason && sellerPay < 0) {
      item.otherExpenses += Math.abs(sellerPay)
    }

    if (!knownReason && reasonRaw) {
      unknownReasons.set(reasonRaw, (unknownReasons.get(reasonRaw) || 0) + 1)
    }
  }

  const articles = Array.from(grouped.values())
    .map(recalcArticle)
    .sort((a, b) => b.salesPay - a.salesPay)

  return {
    articles,
    unknownReasons: Array.from(unknownReasons.entries())
      .map(([reason, count]) => ({ reason, count }))
      .sort((a, b) => b.count - a.count)
  }
}

export function calcSummary(articles) {
  return articles.reduce(
    (acc, item) => {
      acc.salesPay += item.salesPay
      acc.saleQty += item.saleQty
      acc.logistics += item.logistics
      acc.returns += item.returns
      acc.storage += item.storage
      acc.holding += item.holding
      acc.penalty += item.penalty
      acc.acceptance += item.acceptance
      acc.otherExpenses += item.otherExpenses
      acc.totalCost += item.totalCost
      acc.profit += item.profit
      acc.rowsCount += item.rowsCount
      acc.wbExpenses += item.wbExpenses
      return acc
    },
    {
      salesPay: 0,
      saleQty: 0,
      logistics: 0,
      returns: 0,
      storage: 0,
      holding: 0,
      penalty: 0,
      acceptance: 0,
      otherExpenses: 0,
      wbExpenses: 0,
      totalCost: 0,
      profit: 0,
      rowsCount: 0
    }
  )
}

export function buildExportRows(articles) {
  return articles.map((item) => ({
    'Артикул поставщика': item.article,
    'Код номенклатуры': item.nmCode,
    Название: item.name,
    Баркод: item.barcode,
    Предмет: item.subject,
    'Строк в отчёте': item.rowsCount,
    'Продано шт.': round2(item.saleQty),
    'Продажа к перечислению продавцу': round2(item.salesPay),
    Логистика: round2(item.logistics),
    Возврат: round2(item.returns),
    Хранение: round2(item.storage),
    Удержание: round2(item.holding),
    Штраф: round2(item.penalty),
    Приёмка: round2(item.acceptance),
    'Прочие расходы': round2(item.otherExpenses),
    'Все расходы WB': round2(item.wbExpenses),
    'Себестоимость / шт.': round2(item.costPerItem),
    'Себестоимость всего': round2(item.totalCost),
    'Чистая прибыль': round2(item.profit),
    'Маржа %': round2(item.margin)
  }))
}
