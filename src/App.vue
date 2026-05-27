<script setup>
import { computed, onMounted, ref, toRaw } from 'vue'
import * as XLSX from 'xlsx'
import { loadDashboardState, saveDashboardState } from './lib/dashboard-db'

const approvedHeaders = { 10: 'Approved OT 1.5x', 11: 'Approved OT 2.0x' }
const sampleWorkbookUrl = `${import.meta.env.BASE_URL}sample.xlsx`
const allSheetsKey = '__all__'

const fileInput = ref(null)
const allData = ref({})
const rawRows = ref({})
const fileMeta = ref(null)
const workbookFile = ref(null)
const mods = ref({})
const currentSheet = ref('')
const currentPeriods = ref([])
const editKey = ref(null)
const modalRow = ref(null)
const editForm = ref({ a15: '', a20: '' })
const employeeSearch = ref('')
const managedEmployees = ref([])
const newEmployeeName = ref('')
const nameManagerError = ref('')
const importReport = ref(null)
const rowDeleteReport = ref(null)
const selectedRowKeys = ref({})
const dragOver = ref(false)
const isHydrating = ref(true)
const persistenceError = ref('')
const visibleColumnKeys = ref([])
const visibleTeamSummaryColumnKeys = ref([])

const teamSummaryColumnDefs = [
  { key: 'employee', label: 'Employee', cellClass: 'px-5 py-4' },
  { key: 'rowCount', label: 'Records', cellClass: 'px-4 py-4 tabular-nums text-slate-700' },
  { key: 'daysWorked', label: 'Days', cellClass: 'px-4 py-4 tabular-nums text-slate-700' },
  { key: 'regularHours', label: 'Regular', cellClass: 'px-4 py-4 tabular-nums text-slate-700' },
  { key: 'submitted15', label: 'OT 1.5x sub', cellClass: 'px-4 py-4 tabular-nums text-amber-700', tone: 'text-amber-800' },
  { key: 'submitted20', label: 'OT 2.0x sub', cellClass: 'px-4 py-4 tabular-nums text-amber-700', tone: 'text-amber-800' },
  { key: 'approved15', label: 'OT 1.5x approved by PMO', cellClass: 'px-4 py-4 tabular-nums text-emerald-700', tone: 'text-emerald-800' },
  { key: 'approved20', label: 'OT 2.0x approved by PMO', cellClass: 'px-4 py-4 tabular-nums text-emerald-700', tone: 'text-emerald-800' },
  { key: 'pending', label: 'Pending', cellClass: 'px-4 py-4' },
]

const defaultVisibleTeamSummaryColumnKeys = teamSummaryColumnDefs.map((column) => column.key)

const detailColumnDefs = [
  { key: 'fn', label: 'First name', cellClass: 'whitespace-nowrap px-4 py-3 text-slate-700' },
  { key: 'ln', label: 'Last name', cellClass: 'whitespace-nowrap px-4 py-3 text-slate-700' },
  { key: 'type', label: 'Type', tone: 'text-slate-700' },
  { key: 'date', label: 'Date', cellClass: 'whitespace-nowrap px-4 py-3 tabular-nums text-slate-700' },
  { key: 'day', label: 'Day', cellClass: 'whitespace-nowrap px-4 py-3 text-slate-500' },
  { key: 'in_', label: 'In', cellClass: 'whitespace-nowrap px-4 py-3 tabular-nums text-slate-700' },
  { key: 'out_', label: 'Out', cellClass: 'whitespace-nowrap px-4 py-3 tabular-nums text-slate-700' },
  { key: 'shiftH', label: 'Shift hrs', cellClass: 'whitespace-nowrap px-4 py-3 tabular-nums text-slate-700' },
  { key: 'regH', label: 'Reg hrs', tone: 'text-slate-700' },
  { key: 'ot15', label: 'OT 1.5x sub', tone: 'text-amber-800' },
  { key: 'ot20', label: 'OT 2.0x sub', tone: 'text-amber-800' },
  { key: 'a15', label: 'OT 1.5x approved by PMO', tone: 'text-emerald-800' },
  { key: 'a20', label: 'OT 2.0x approved by PMO', tone: 'text-emerald-800' },
  { key: 'shiftType', label: 'Shift type', cellClass: 'whitespace-nowrap px-4 py-3 text-slate-600' },
  { key: 'checkNote', label: 'Check note', cellClass: 'max-w-72 px-4 py-3 whitespace-normal break-words text-slate-500', title: true },
  { key: 'site', label: 'Site', cellClass: 'whitespace-nowrap px-4 py-3 text-slate-700' },
  { key: 'lafha', label: 'LAFHA', cellClass: 'whitespace-nowrap px-4 py-3 text-slate-600' },
  { key: 'jobNo', label: 'Job no.', cellClass: 'whitespace-nowrap px-4 py-3 tabular-nums text-slate-600' },
  { key: 'empNote', label: 'Employee note', cellClass: 'max-w-80 px-4 py-3 whitespace-normal break-words text-slate-500', title: true },
  { key: 'mgrNote', label: 'Manager note', cellClass: 'max-w-80 px-4 py-3 whitespace-normal break-words text-slate-500', title: true },
]

const defaultVisibleColumnKeys = detailColumnDefs.map((column) => column.key)

const employeeNames = computed(() => Object.keys(allData.value))
const sortedManagedEmployees = computed(() =>
  [...managedEmployees.value].sort((a, b) => a.localeCompare(b, 'en', { sensitivity: 'base' })),
)
const managedEmployeeLookup = computed(() =>
  new Map(sortedManagedEmployees.value.map((name) => [normalizeManagedName(name), name])),
)

function normalizeManagedName(value) {
  return String(value ?? '').trim().replace(/\s+/g, ' ').toLowerCase()
}

function compactManagedName(value) {
  return normalizeManagedName(value).replace(/[^a-z0-9]/g, '')
}

function getDateKey(date) {
  const year = date.getFullYear()
  const month = String(date.getMonth() + 1).padStart(2, '0')
  const day = String(date.getDate()).padStart(2, '0')
  return `${year}-${month}-${day}`
}

function downloadBlob(blob, filename) {
  const objectUrl = URL.createObjectURL(blob)
  const link = document.createElement('a')
  link.href = objectUrl
  link.download = filename
  link.style.display = 'none'
  document.body.append(link)
  link.click()
  link.remove()
  window.setTimeout(() => URL.revokeObjectURL(objectUrl), 1000)
}

function levenshteinDistance(source, target) {
  if (source === target) {
    return 0
  }

  if (!source.length) {
    return target.length
  }

  if (!target.length) {
    return source.length
  }

  const previous = Array.from({ length: target.length + 1 }, (_, index) => index)

  for (let row = 1; row <= source.length; row += 1) {
    let diagonal = previous[0]
    previous[0] = row

    for (let column = 1; column <= target.length; column += 1) {
      const nextDiagonal = previous[column]
      const cost = source[row - 1] === target[column - 1] ? 0 : 1
      previous[column] = Math.min(
        previous[column] + 1,
        previous[column - 1] + 1,
        diagonal + cost,
      )
      diagonal = nextDiagonal
    }
  }

  return previous[target.length]
}

function findManagedNameConflict(candidate, excludedName = '') {
  const normalizedCandidate = normalizeManagedName(candidate)
  const compactCandidate = compactManagedName(candidate)

  for (const existingName of managedEmployees.value) {
    if (existingName === excludedName) {
      continue
    }

    const normalizedExisting = normalizeManagedName(existingName)
    if (normalizedExisting === normalizedCandidate) {
      return { type: 'duplicate', name: existingName }
    }

    const compactExisting = compactManagedName(existingName)
    const longestLength = Math.max(compactCandidate.length, compactExisting.length)
    if (longestLength < 5) {
      continue
    }

    const distance = levenshteinDistance(compactCandidate, compactExisting)
    const allowedDistance = longestLength >= 8 ? 2 : 1
    if (distance <= allowedDistance) {
      return { type: 'typo', name: existingName }
    }
  }

  return null
}

function filterRowsByPeriod(rows, periodKeys) {
  if (!Array.isArray(periodKeys) || periodKeys.length === 0) {
    return rows
  }

  const selectedPeriods = new Set(periodKeys)
  return rows.filter((row) => selectedPeriods.has(periodSat(row.date).toISOString()))
}

const filteredRows = computed(() => {
  const rows = currentSheet.value === allSheetsKey
    ? Object.values(allData.value).flatMap((sheetRows) => sheetRows)
    : allData.value[currentSheet.value] ?? []
  return [...filterRowsByPeriod(rows, currentPeriods.value)].sort((left, right) => {
    const timeDifference = right.date.getTime() - left.date.getTime()
    if (timeDifference !== 0) {
      return timeDifference
    }

    return right.ri - left.ri
  })
})

const availablePeriods = computed(() => {
  const map = new Map()

  for (const rows of Object.values(allData.value)) {
    for (const row of rows) {
      const start = periodSat(row.date)
      map.set(start.toISOString(), start)
    }
  }

  return [...map.entries()].sort((a, b) => b[0].localeCompare(a[0]))
})

const totalRecords = computed(() =>
  Object.values(allData.value).reduce(
    (sum, rows) => sum + filterRowsByPeriod(rows, currentPeriods.value).length,
    0,
  ),
)

const summary = computed(() => {
  let daysWorked = 0
  let regularHours = 0
  let submitted15 = 0
  let submitted20 = 0
  let approved15 = 0
  let approved20 = 0
  let pending = 0

  for (const row of filteredRows.value) {
    const rowType = String(row.type ?? '').toLowerCase()
    const approved15Value = getEffectiveApproval(row, 'a15')
    const approved20Value = getEffectiveApproval(row, 'a20')

    if (!rowType.includes('leave') && !rowType.includes('sick')) {
      daysWorked += 1
    }

    regularHours += row.regH
    submitted15 += row.ot15
    submitted20 += row.ot20

    if (approved15Value != null) {
      approved15 += approved15Value
    }

    if (approved20Value != null) {
      approved20 += approved20Value
    }

    if ((row.ot15 > 0 || row.ot20 > 0) && approved15Value == null && approved20Value == null) {
      pending += 1
    }
  }

  return {
    daysWorked,
    regularHours,
    submitted15,
    submitted20,
    approved15,
    approved20,
    pending,
  }
})

const teamSummaryRows = computed(() => {
  return employeeNames.value
    .map((sheetName) => {
      const rows = filterRowsByPeriod(allData.value[sheetName] ?? [], currentPeriods.value)
      let daysWorked = 0
      let regularHours = 0
      let submitted15 = 0
      let submitted20 = 0
      let approved15 = 0
      let approved20 = 0
      let pending = 0

      for (const row of rows) {
        const rowType = String(row.type ?? '').toLowerCase()
        const approved15Value = getEffectiveApproval(row, 'a15')
        const approved20Value = getEffectiveApproval(row, 'a20')

        if (!rowType.includes('leave') && !rowType.includes('sick')) {
          daysWorked += 1
        }

        regularHours += row.regH
        submitted15 += row.ot15
        submitted20 += row.ot20

        if (approved15Value != null) {
          approved15 += approved15Value
        }

        if (approved20Value != null) {
          approved20 += approved20Value
        }

        if ((row.ot15 > 0 || row.ot20 > 0) && approved15Value == null && approved20Value == null) {
          pending += 1
        }
      }

      const firstRow = (allData.value[sheetName] ?? [])[0]
      const displayName = `${firstRow?.fn ?? ''} ${firstRow?.ln ?? ''}`.trim() || sheetName

      return {
        sheetName,
        displayName,
        rowCount: rows.length,
        daysWorked,
        regularHours,
        submitted15,
        submitted20,
        approved15,
        approved20,
        pending,
      }
    })
    .sort((a, b) => {
      if (b.pending !== a.pending) {
        return b.pending - a.pending
      }

      return a.displayName.localeCompare(b.displayName)
    })
})

const filteredEmployeeSummaries = computed(() => {
  const query = employeeSearch.value.trim().toLowerCase()
  if (!query) {
    return teamSummaryRows.value
  }

  return teamSummaryRows.value.filter((employee) =>
    [employee.displayName, employee.sheetName].some((value) => value.toLowerCase().includes(query)),
  )
})

const isViewingAllEmployees = computed(() => currentSheet.value === allSheetsKey)

const currentEmployeeSummary = computed(() => {
  if (isViewingAllEmployees.value) {
    return null
  }
  return teamSummaryRows.value.find((employee) => employee.sheetName === currentSheet.value) ?? null
})

const teamTotals = computed(() => {
  return teamSummaryRows.value.reduce(
    (totals, employee) => ({
      rowCount: totals.rowCount + employee.rowCount,
      regularHours: totals.regularHours + employee.regularHours,
      submitted15: totals.submitted15 + employee.submitted15,
      submitted20: totals.submitted20 + employee.submitted20,
      approved15: totals.approved15 + employee.approved15,
      approved20: totals.approved20 + employee.approved20,
      pending: totals.pending + employee.pending,
    }),
    {
      rowCount: 0,
      regularHours: 0,
      submitted15: 0,
      submitted20: 0,
      approved15: 0,
      approved20: 0,
      pending: 0,
    },
  )
})

const selectedVisibleRowKeys = computed(() =>
  filteredRows.value.map((row) => getRowKey(row)).filter((rowKey) => selectedRowKeys.value[rowKey]),
)

const selectedRowCount = computed(() => selectedVisibleRowKeys.value.length)

const allVisibleRowsSelected = computed(() =>
  filteredRows.value.length > 0 && selectedRowCount.value === filteredRows.value.length,
)

const editedCount = computed(() => Object.keys(mods.value).length)

const hasData = computed(() => employeeNames.value.length > 0)
const visibleTeamSummaryColumns = computed(() => {
  const selectedKeys = new Set(
    visibleTeamSummaryColumnKeys.value.length > 0
      ? visibleTeamSummaryColumnKeys.value
      : defaultVisibleTeamSummaryColumnKeys,
  )

  return teamSummaryColumnDefs.filter((column) => selectedKeys.has(column.key))
})
const visibleTeamSummaryColumnCountLabel = computed(
  () => `${visibleTeamSummaryColumns.value.length} of ${teamSummaryColumnDefs.length} visible`,
)
const visibleDetailColumns = computed(() => {
  const selectedKeys = new Set(
    visibleColumnKeys.value.length > 0 ? visibleColumnKeys.value : defaultVisibleColumnKeys,
  )

  return detailColumnDefs.filter((column) => selectedKeys.has(column.key))
})
const visibleColumnCountLabel = computed(
  () => `${visibleDetailColumns.value.length} of ${detailColumnDefs.length} visible`,
)
const selectedPeriodLabel = computed(() => {
  if (currentPeriods.value.length === 0) {
    return 'All periods'
  }

  if (currentPeriods.value.length === 1) {
    const match = availablePeriods.value.find(([periodKey]) => periodKey === currentPeriods.value[0])
    return match ? getPeriodLabel(match[1]) : '1 period selected'
  }

  return `${currentPeriods.value.length} periods selected`
})

const recordLabel = computed(() => {
  const count = filteredRows.value.length
  const recordText = count === 1 ? 'record' : 'records'
  const editText = editedCount.value === 1 ? 'edit' : 'edits'
  return `Showing ${count} ${recordText} and ${editedCount.value} saved ${editText}`
})

const modalMeta = computed(() => {
  if (!modalRow.value) {
    return ''
  }

  const row = modalRow.value
  const site = row.site || 'No site'
  const jobNo = row.jobNo || 'No job number'
  return `${row.fn} ${row.ln} · ${formatFullDate(row.date)} · ${row.type || 'Unspecified'} · ${site} · ${jobNo}`
})

onMounted(async () => {
  try {
    const savedState = await loadDashboardState()
    if (savedState) {
      await hydrateFromSavedState(savedState)
    }
  } catch (error) {
    console.error('Failed to restore dashboard state', error)
    persistenceError.value = getErrorMessage(error)
  }
  isHydrating.value = false
})

async function addManagedEmployee() {
  const candidate = newEmployeeName.value.trim()
  if (!candidate) {
    nameManagerError.value = 'Enter a sheet name before adding it to the approved list.'
    return
  }

  const conflict = findManagedNameConflict(candidate)
  if (conflict?.type === 'duplicate') {
    nameManagerError.value = `"${conflict.name}" is already in the approved list.`
    return
  }

  if (conflict?.type === 'typo') {
    nameManagerError.value = `"${candidate}" looks too close to "${conflict.name}". Reuse the existing name to avoid typos.`
    return
  }

  managedEmployees.value = [...managedEmployees.value, candidate]
  newEmployeeName.value = ''
  nameManagerError.value = ''
  await persistState()
}

function clearRowSelection() {
  selectedRowKeys.value = {}
}

function isRowSelected(rowKey) {
  return Boolean(selectedRowKeys.value[rowKey])
}

function toggleRowSelection(rowKey) {
  selectedRowKeys.value = {
    ...selectedRowKeys.value,
    [rowKey]: !selectedRowKeys.value[rowKey],
  }
}

function toggleSelectAllVisibleRows() {
  if (allVisibleRowsSelected.value) {
    const nextSelected = { ...selectedRowKeys.value }
    for (const row of filteredRows.value) {
      delete nextSelected[getRowKey(row)]
    }
    selectedRowKeys.value = nextSelected
    return
  }

  const nextSelected = { ...selectedRowKeys.value }
  for (const row of filteredRows.value) {
    nextSelected[getRowKey(row)] = true
  }
  selectedRowKeys.value = nextSelected
}

async function removeManagedEmployee(name) {
  managedEmployees.value = managedEmployees.value.filter((employee) => employee !== name)
  nameManagerError.value = ''
  await persistState()
}

function triggerImport() {
  fileInput.value?.click()
}

async function downloadSampleWorkbook() {
  try {
    const response = await fetch(sampleWorkbookUrl)
    if (!response.ok) {
      throw new Error(`Sample download failed with status ${response.status}`)
    }

    const blob = await response.blob()
    downloadBlob(blob, 'sample.xlsx')
  } catch (error) {
    console.error('Failed to download sample workbook', error)
    importReport.value = {
      level: 'error',
      summary: 'The sample workbook could not be downloaded.',
      details: [getErrorMessage(error)],
    }
  }
}

function onFileChange(event) {
  const [file] = event.target.files ?? []
  if (file) {
    void importWorkbook(file)
  }
  event.target.value = ''
}

function onDrop(event) {
  dragOver.value = false
  const [file] = event.dataTransfer?.files ?? []
  if (file) {
    void importWorkbook(file)
  }
}

async function importWorkbook(file) {
  rowDeleteReport.value = null
  clearRowSelection()

  if (managedEmployees.value.length === 0) {
    importReport.value = {
      level: 'error',
      summary: 'Add at least one approved sheet name before importing a workbook.',
      details: [],
    }
    return
  }

  try {
    const buffer = await file.arrayBuffer()
    const importTime = new Date().toISOString()
    const result = mergeWorkbookData(buffer, {
      name: file.name,
      size: file.size,
      importedAt: importTime,
    })

    if (result.nextData && result.nextRawRows) {
      applyDashboardState(result.nextData, result.nextRawRows, result.nextFileMeta, result.nextSheet)
      currentPeriods.value = []
      await persistState()
    }

    const details = [...result.errors, ...result.warnings]
    if (result.importedRows > 0) {
      importReport.value = {
        level: details.length > 0 ? 'warning' : 'success',
        summary: `Imported ${result.importedRows} row${result.importedRows === 1 ? '' : 's'} from ${result.importedSheets.length} employee sheet${result.importedSheets.length === 1 ? '' : 's'}.`,
        details,
      }
      return
    }

    importReport.value = {
      level: 'error',
      summary: 'No rows were imported from this workbook.',
      details,
    }
  } catch (error) {
    console.error('Failed to import workbook', error)
    importReport.value = {
      level: 'error',
      summary: 'The workbook could not be imported.',
      details: [getErrorMessage(error)],
    }
  }
}

function applyWorkbookData(buffer, nextFileMeta) {
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: false })
  const nextData = {}
  const nextRawRows = {}

  for (const sheetName of workbook.SheetNames) {
    const worksheet = workbook.Sheets[sheetName]
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null, raw: true })
    nextRawRows[sheetName] = rows
    nextData[sheetName] = parseSheetRows(rows, sheetName)
  }

  applyDashboardState(nextData, nextRawRows, nextFileMeta, workbook.SheetNames[0] ?? '')
}

function mergeWorkbookData(buffer, nextFileMeta) {
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: false })
  const nextRawRows = cloneForStorage(rawRows.value)
  const existingDateKeys = new Map(
    Object.entries(allData.value).map(([sheetName, rows]) => [
      sheetName,
      new Set(rows.map((row) => getDateKey(row.date))),
    ]),
  )
  const importedSheets = new Set()
  const errors = []
  const warnings = []
  let importedRows = 0

  for (const originalSheetName of workbook.SheetNames) {
    const approvedSheetName = managedEmployeeLookup.value.get(normalizeManagedName(originalSheetName))
    if (!approvedSheetName) {
      const nearMatch = findManagedNameConflict(originalSheetName)
      if (nearMatch?.type === 'typo') {
        errors.push(`Sheet "${originalSheetName}" was skipped because it looks like "${nearMatch.name}". Fix the sheet name typo first.`)
      } else {
        errors.push(`Sheet "${originalSheetName}" was skipped because it is not in the approved employee list.`)
      }
      continue
    }

    const targetSheetName = employeeNames.value.find(
      (sheetName) => normalizeManagedName(sheetName) === normalizeManagedName(approvedSheetName),
    ) ?? approvedSheetName

    const worksheet = workbook.Sheets[originalSheetName]
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null, raw: true })
    const parsedRows = parseSheetRows(rows, targetSheetName)
    if (parsedRows.length === 0) {
      warnings.push(`Sheet "${originalSheetName}" has no valid timesheet rows to import.`)
      continue
    }

    if (!nextRawRows[targetSheetName]) {
      nextRawRows[targetSheetName] = [
        Array.isArray(rows[0]) ? [...rows[0]] : [],
        Array.isArray(rows[1]) ? [...rows[1]] : [],
      ]
    }

    if (!existingDateKeys.has(targetSheetName)) {
      existingDateKeys.set(targetSheetName, new Set())
    }

    const dateKeys = existingDateKeys.get(targetSheetName)
    const importedDateKeys = new Set()
    let sheetImportedRows = 0

    for (const parsedRow of parsedRows) {
      const dateKey = getDateKey(parsedRow.date)
      if (dateKeys.has(dateKey) || importedDateKeys.has(dateKey)) {
        errors.push(`Duplicate date ${formatFullDate(parsedRow.date)} for "${targetSheetName}" was skipped.`)
        continue
      }

      const rawRow = rows[parsedRow.ri]
      nextRawRows[targetSheetName].push(Array.isArray(rawRow) ? [...rawRow] : [])
      dateKeys.add(dateKey)
      importedDateKeys.add(dateKey)
      importedRows += 1
      sheetImportedRows += 1
    }

    if (sheetImportedRows > 0) {
      importedSheets.add(targetSheetName)
    } else {
      warnings.push(`Sheet "${originalSheetName}" was skipped because all of its rows already exist.`)
    }
  }

  if (importedRows === 0) {
    return {
      nextData: null,
      nextRawRows: null,
      nextFileMeta: null,
      nextSheet: currentSheet.value,
      importedRows,
      importedSheets: [],
      errors,
      warnings,
    }
  }

  const nextData = {}
  for (const [sheetName, rows] of Object.entries(nextRawRows)) {
    nextData[sheetName] = parseSheetRows(rows, sheetName)
  }

  const nextSheet = nextData[currentSheet.value]
    ? currentSheet.value
    : [...importedSheets][0] ?? Object.keys(nextData)[0] ?? ''

  return {
    nextData,
    nextRawRows,
    nextFileMeta,
    nextSheet,
    importedRows,
    importedSheets: [...importedSheets],
    errors,
    warnings,
  }
}

function applyDashboardState(nextData, nextRawRows, nextFileMeta, nextSheet) {
  allData.value = nextData
  rawRows.value = nextRawRows
  workbookFile.value = null
  currentSheet.value = nextSheet
  fileMeta.value = nextFileMeta
}

function parseSheetRows(rows, sheetName) {
  const parsed = []

  for (let index = 2; index < rows.length; index += 1) {
    const row = rows[index]
    if (!row || row[3] == null) {
      continue
    }

    const parsedDate = normalizeDate(row[3])
    if (!parsedDate) {
      continue
    }

    parsed.push({
      ri: index,
      sn: sheetName,
      fn: row[0] || '',
      ln: row[1] || '',
      type: row[2] || '',
      date: parsedDate,
      in_: formatTime(row[4]),
      out_: formatTime(row[5]),
      shiftH: row[6] || '',
      regH: toNumber(row[7]),
      ot15: toNumber(row[8]),
      ot20: toNumber(row[9]),
      a15: row[10] != null && row[10] !== '' ? toNumber(row[10]) : null,
      a20: row[11] != null && row[11] !== '' ? toNumber(row[11]) : null,
      shiftType: row[12] || '',
      checkNote: row[13] || '',
      site: row[14] || '',
      lafha: row[15] || '',
      jobNo: row[16] || '',
      empNote: row[17] || '',
      mgrNote: row[18] || '',
    })
  }

  return parsed
}

function normalizeDate(value) {
  if (value instanceof Date) {
    const normalized = new Date(value.getFullYear(), value.getMonth(), value.getDate())
    if (value.getHours() >= 12) {
      normalized.setDate(normalized.getDate() + 1)
    }
    return normalized
  }

  if (typeof value === 'number') {
    const parsedCode = XLSX.SSF.parse_date_code(value)
    if (!parsedCode) {
      return null
    }

    return new Date(parsedCode.y, parsedCode.m - 1, parsedCode.d)
  }

  if (typeof value === 'string') {
    const trimmedValue = value.trim()
    if (!trimmedValue) {
      return null
    }

    const isoMatch = trimmedValue.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/)
    if (isoMatch) {
      return new Date(Number(isoMatch[1]), Number(isoMatch[2]) - 1, Number(isoMatch[3]))
    }

    const auMatch = trimmedValue.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/)
    if (auMatch) {
      return new Date(Number(auMatch[3]), Number(auMatch[2]) - 1, Number(auMatch[1]))
    }

    const parsedDate = new Date(trimmedValue)
    if (!Number.isNaN(parsedDate.getTime())) {
      return new Date(parsedDate.getFullYear(), parsedDate.getMonth(), parsedDate.getDate())
    }

    return null
  }

  const parsedDate = new Date(value)
  if (Number.isNaN(parsedDate.getTime())) {
    return null
  }

  return new Date(parsedDate.getFullYear(), parsedDate.getMonth(), parsedDate.getDate())
}

function toNumber(value) {
  const parsed = Number.parseFloat(value)
  return Number.isNaN(parsed) ? 0 : parsed
}

function formatTime(value) {
  if (!value) {
    return ''
  }

  if (value instanceof Date) {
    return value.toTimeString().slice(0, 5)
  }

  if (typeof value === 'number') {
    const minutes = Math.round(value * 1440)
    const hours = String(Math.floor(minutes / 60) % 24).padStart(2, '0')
    const mins = String(minutes % 60).padStart(2, '0')
    return `${hours}:${mins}`
  }

  return String(value)
}

function periodSat(date) {
  const start = new Date(date)
  const offset = (start.getDay() - 6 + 7) % 7
  start.setDate(start.getDate() - offset)
  start.setHours(0, 0, 0, 0)
  return start
}

function periodFri(start) {
  const end = new Date(start)
  end.setDate(end.getDate() + 6)
  return end
}

function formatShortDate(date) {
  return new Intl.DateTimeFormat('en-AU', { day: 'numeric', month: 'short' }).format(date)
}

function formatFullDate(date) {
  return new Intl.DateTimeFormat('en-AU', {
    weekday: 'short',
    day: 'numeric',
    month: 'short',
    year: 'numeric',
  }).format(date)
}

function formatWeekday(date) {
  return new Intl.DateTimeFormat('en-AU', { weekday: 'short' }).format(date)
}

function formatHours(value) {
  return value > 0 ? value.toFixed(2) : '—'
}

function getEffectiveApproval(row, key) {
  const rowKey = getRowKey(row)
  if (mods.value[rowKey]) {
    return mods.value[rowKey][key]
  }
  return row[key]
}

function getRowKey(row) {
  return `${row.sn}_${row.ri}`
}

function getPeriodLabel(periodStart) {
  return `${formatShortDate(periodStart)} - ${formatShortDate(periodFri(periodStart))}`
}

function getTypeBadgeClass(type) {
  const normalized = String(type ?? '').toLowerCase()
  if (normalized.includes('leave') || normalized.includes('sick')) {
    return 'bg-rose-50 text-rose-700 ring-rose-200'
  }
  if (normalized.includes('tech')) {
    return 'bg-sky-50 text-sky-700 ring-sky-200'
  }
  return 'bg-slate-100 text-slate-700 ring-slate-200'
}

function isColumnVisible(columnKey) {
  const selectedKeys = visibleColumnKeys.value.length > 0
    ? visibleColumnKeys.value
    : defaultVisibleColumnKeys
  return selectedKeys.includes(columnKey)
}

function isTeamSummaryColumnVisible(columnKey) {
  const selectedKeys = visibleTeamSummaryColumnKeys.value.length > 0
    ? visibleTeamSummaryColumnKeys.value
    : defaultVisibleTeamSummaryColumnKeys
  return selectedKeys.includes(columnKey)
}

function toggleTeamSummaryColumnVisibility(columnKey) {
  const currentKeys = visibleTeamSummaryColumnKeys.value.length > 0
    ? [...visibleTeamSummaryColumnKeys.value]
    : [...defaultVisibleTeamSummaryColumnKeys]

  if (currentKeys.includes(columnKey)) {
    if (currentKeys.length === 1) {
      return
    }
    visibleTeamSummaryColumnKeys.value = currentKeys.filter((key) => key !== columnKey)
  } else {
    visibleTeamSummaryColumnKeys.value = teamSummaryColumnDefs
      .map((column) => column.key)
      .filter((key) => key === columnKey || currentKeys.includes(key))
  }

  void persistState()
}

function showAllTeamSummaryColumns() {
  visibleTeamSummaryColumnKeys.value = [...defaultVisibleTeamSummaryColumnKeys]
  void persistState()
}

function getTeamSummaryValue(employee, columnKey) {
  switch (columnKey) {
    case 'employee':
      return employee.displayName
    case 'rowCount':
    case 'daysWorked':
    case 'pending':
      return employee[columnKey]
    case 'regularHours':
      return employee.regularHours.toFixed(1)
    case 'submitted15':
      return employee.submitted15.toFixed(2)
    case 'submitted20':
      return employee.submitted20.toFixed(2)
    case 'approved15':
      return employee.approved15.toFixed(2)
    case 'approved20':
      return employee.approved20.toFixed(2)
    default:
      return ''
  }
}

function toggleColumnVisibility(columnKey) {
  const currentKeys = visibleColumnKeys.value.length > 0
    ? [...visibleColumnKeys.value]
    : [...defaultVisibleColumnKeys]

  if (currentKeys.includes(columnKey)) {
    if (currentKeys.length === 1) {
      return
    }
    visibleColumnKeys.value = currentKeys.filter((key) => key !== columnKey)
  } else {
    visibleColumnKeys.value = detailColumnDefs
      .map((column) => column.key)
      .filter((key) => key === columnKey || currentKeys.includes(key))
  }

  void persistState()
}

function showAllColumns() {
  visibleColumnKeys.value = [...defaultVisibleColumnKeys]
  void persistState()
}

function getColumnValue(row, columnKey) {
  switch (columnKey) {
    case 'date':
      return formatShortDate(row.date)
    case 'day':
      return formatWeekday(row.date)
    case 'regH':
    case 'ot15':
    case 'ot20':
      return formatHours(row[columnKey])
    case 'a15':
    case 'a20': {
      const approval = getEffectiveApproval(row, columnKey)
      return approval != null ? approval.toFixed(2) : '—'
    }
    default:
      return row[columnKey] || '—'
  }
}

function getColumnCellClass(row, column) {
  if (column.cellClass) {
    return column.cellClass
  }

  switch (column.key) {
    case 'type':
      return 'whitespace-nowrap px-4 py-3'
    case 'regH':
      return 'whitespace-nowrap px-4 py-3 tabular-nums text-slate-700'
    case 'ot15':
      return `whitespace-nowrap px-4 py-3 tabular-nums ${row.ot15 > 0 ? 'font-semibold text-amber-700' : 'text-slate-400'}`
    case 'ot20':
      return `whitespace-nowrap px-4 py-3 tabular-nums ${row.ot20 > 0 ? 'font-semibold text-amber-700' : 'text-slate-400'}`
    case 'a15':
      return `whitespace-nowrap px-4 py-3 tabular-nums ${getEffectiveApproval(row, 'a15') != null ? 'font-semibold text-emerald-700' : 'text-slate-400'}`
    case 'a20':
      return `whitespace-nowrap px-4 py-3 tabular-nums ${getEffectiveApproval(row, 'a20') != null ? 'font-semibold text-emerald-700' : 'text-slate-400'}`
    default:
      return 'whitespace-nowrap px-4 py-3 text-slate-700'
  }
}

function getNotes(row) {
  return [row.empNote, row.mgrNote ? `Mgr: ${row.mgrNote}` : ''].filter(Boolean).join(' · ')
}

function selectSheet(sheetName) {
  currentSheet.value = sheetName
  currentPeriods.value = []
  clearRowSelection()
  rowDeleteReport.value = null
  void persistState()
}

function selectAllSheets() {
  currentSheet.value = allSheetsKey
  currentPeriods.value = []
  clearRowSelection()
  rowDeleteReport.value = null
  void persistState()
}

function isPeriodSelected(periodKey) {
  return currentPeriods.value.includes(periodKey)
}

function clearPeriodSelection() {
  currentPeriods.value = []
  clearRowSelection()
  rowDeleteReport.value = null
  void persistState()
}

function togglePeriodSelection(periodKey) {
  if (isPeriodSelected(periodKey)) {
    currentPeriods.value = currentPeriods.value.filter((key) => key !== periodKey)
  } else {
    currentPeriods.value = [...currentPeriods.value, periodKey]
  }

  clearRowSelection()
  rowDeleteReport.value = null
  void persistState()
}

function openEdit(row) {
  editKey.value = getRowKey(row)
  modalRow.value = row
  editForm.value = {
    a15: getEffectiveApproval(row, 'a15') ?? '',
    a20: getEffectiveApproval(row, 'a20') ?? '',
  }
}

function closeModal() {
  editKey.value = null
  modalRow.value = null
  editForm.value = { a15: '', a20: '' }
}

function getDiffLabel(submitted, approved) {
  if (approved === '' || approved == null) {
    return { tone: 'text-slate-500', text: '' }
  }

  const approvedNumber = Number.parseFloat(approved)
  if (Number.isNaN(approvedNumber)) {
    return { tone: 'text-slate-500', text: '' }
  }

  const diff = approvedNumber - submitted
  if (diff === 0) {
    return { tone: 'text-slate-500', text: 'Matches submitted hours' }
  }
  if (diff > 0) {
    return { tone: 'text-emerald-700', text: `+${diff.toFixed(2)} above submitted` }
  }
  return { tone: 'text-rose-700', text: `${diff.toFixed(2)} below submitted` }
}

async function saveEdit() {
  if (!modalRow.value || !editKey.value) {
    return
  }

  mods.value[editKey.value] = {
    a15: editForm.value.a15 === '' ? null : Number.parseFloat(editForm.value.a15),
    a20: editForm.value.a20 === '' ? null : Number.parseFloat(editForm.value.a20),
  }

  closeModal()
  await persistState()
}

async function deleteSelectedRows() {
  if (!currentSheet.value || currentSheet.value === allSheetsKey || selectedRowCount.value === 0) {
    return
  }

  const confirmed = window.confirm(
    `Delete ${selectedRowCount.value} selected row${selectedRowCount.value === 1 ? '' : 's'} from saved workbook data? This updates IndexedDB and cannot be undone.`,
  )
  if (!confirmed) {
    return
  }

  const nextRawRows = cloneForStorage(rawRows.value)
  const sheetRows = nextRawRows[currentSheet.value] ? [...nextRawRows[currentSheet.value]] : []
  const selectedKeys = new Set(selectedVisibleRowKeys.value)
  const nextMods = cloneForStorage(mods.value)
  let deletedRows = 0

  for (const row of filteredRows.value) {
    const rowKey = getRowKey(row)
    if (!selectedKeys.has(rowKey)) {
      continue
    }

    if (sheetRows[row.ri] != null) {
      sheetRows[row.ri] = null
      deletedRows += 1
    }
    delete nextMods[rowKey]
  }

  if (deletedRows === 0) {
    rowDeleteReport.value = {
      level: 'error',
      summary: 'No selected rows could be deleted.',
    }
    return
  }

  nextRawRows[currentSheet.value] = sheetRows
  const nextData = {}
  for (const [sheetName, rows] of Object.entries(nextRawRows)) {
    nextData[sheetName] = parseSheetRows(rows, sheetName)
  }

  mods.value = nextMods
  applyDashboardState(nextData, nextRawRows, fileMeta.value, currentSheet.value)
  clearRowSelection()
  closeModal()
  rowDeleteReport.value = {
    level: 'success',
    summary: `Deleted ${deletedRows} row${deletedRows === 1 ? '' : 's'} from saved workbook data.`,
  }
  await persistState()
}

async function exportWorkbook() {
  if (!fileMeta.value) {
    return
  }

  try {
    const workbook = XLSX.utils.book_new()

    for (const [sheetName, rows] of Object.entries(rawRows.value)) {
      const sheetRows = rows.map((row) => (row ? [...row] : []))

      for (const parsedRow of allData.value[sheetName] ?? []) {
        const rowKey = getRowKey(parsedRow)
        const mod = mods.value[rowKey]
        if (!mod) {
          continue
        }

        if (sheetRows[parsedRow.ri] == null) {
          sheetRows[parsedRow.ri] = []
        }

        for (const [columnIndex, headerLabel] of Object.entries(approvedHeaders)) {
          const key = columnIndex === '10' ? 'a15' : 'a20'
          sheetRows[parsedRow.ri][Number(columnIndex)] = mod[key]
          if (sheetRows[1]) {
            sheetRows[1][Number(columnIndex)] = headerLabel
          }
        }
      }

      XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(sheetRows), sheetName)
    }

    const exportedArray = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' })
    const exportDate = new Date().toISOString().slice(0, 10)
    const sourceName = String(fileMeta.value.name ?? 'Timesheet').replace(/\.(xlsx|xls)$/i, '')
    downloadBlob(
      new Blob([exportedArray], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      `${sourceName}_PMO_${exportDate}.xlsx`,
    )
  } catch (error) {
    console.error('Failed to export workbook', error)
    importReport.value = {
      level: 'error',
      summary: 'The workbook could not be exported.',
      details: [getErrorMessage(error)],
    }
  }
}

async function exportTeamSummaryWorkbook() {
  try {
    const visibleColumns = visibleTeamSummaryColumns.value
    const headerRow = visibleColumns.map((column) => column.label)
    const summaryRows = filteredEmployeeSummaries.value.map((employee) =>
      visibleColumns.map((column) => {
        if (column.key === 'employee') {
          return `${employee.displayName} (${employee.sheetName})`
        }

        if (column.key === 'pending') {
          return employee.pending > 0 ? `${employee.pending} pending` : 'Complete'
        }

        return getTeamSummaryValue(employee, column.key)
      }),
    )

    const workbook = XLSX.utils.book_new()
    const worksheet = XLSX.utils.aoa_to_sheet([headerRow, ...summaryRows])
    XLSX.utils.book_append_sheet(workbook, worksheet, 'Team Summary')

    const exportedArray = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' })
    const exportDate = new Date().toISOString().slice(0, 10)
    downloadBlob(
      new Blob([exportedArray], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      }),
      `Team_Summary_${exportDate}.xlsx`,
    )
  } catch (error) {
    console.error('Failed to export team summary workbook', error)
    importReport.value = {
      level: 'error',
      summary: 'The team summary could not be exported.',
      details: [getErrorMessage(error)],
    }
  }
}

async function clearSavedData() {
  try {
    allData.value = {}
    rawRows.value = {}
    fileMeta.value = null
    workbookFile.value = null
    mods.value = {}
    currentSheet.value = ''
    currentPeriods.value = []
    persistenceError.value = ''
    importReport.value = null
    rowDeleteReport.value = null
    clearRowSelection()
    closeModal()
    await persistState()
  } catch (error) {
    console.error('Failed to clear dashboard state', error)
    persistenceError.value = getErrorMessage(error)
  }
}

async function persistState() {
  if (isHydrating.value) {
    return
  }

  try {
    await saveDashboardState({
      fileMeta: cloneForStorage(fileMeta.value),
      workbookFile: workbookFile.value,
      allData: cloneForStorage(allData.value),
      rawRows: cloneForStorage(rawRows.value),
      managedEmployees: cloneForStorage(managedEmployees.value),
      mods: cloneForStorage(mods.value),
      currentSheet: currentSheet.value,
      currentPeriods: cloneForStorage(currentPeriods.value),
      visibleTeamSummaryColumnKeys: cloneForStorage(visibleTeamSummaryColumnKeys.value),
      visibleColumnKeys: cloneForStorage(visibleColumnKeys.value),
    })
    persistenceError.value = ''
  } catch (error) {
    console.error('Failed to save dashboard state', error)
    persistenceError.value = getErrorMessage(error)
  }
}

async function hydrateFromSavedState(savedState) {
  fileMeta.value = savedState.fileMeta ?? null
  workbookFile.value = savedState.workbookFile ?? null
  managedEmployees.value = savedState.managedEmployees ?? []
  mods.value = savedState.mods ?? {}
  visibleTeamSummaryColumnKeys.value = Array.isArray(savedState.visibleTeamSummaryColumnKeys) && savedState.visibleTeamSummaryColumnKeys.length > 0
    ? savedState.visibleTeamSummaryColumnKeys.filter((key) => defaultVisibleTeamSummaryColumnKeys.includes(key))
    : [...defaultVisibleTeamSummaryColumnKeys]
  visibleColumnKeys.value = Array.isArray(savedState.visibleColumnKeys) && savedState.visibleColumnKeys.length > 0
    ? savedState.visibleColumnKeys.filter((key) => defaultVisibleColumnKeys.includes(key))
    : [...defaultVisibleColumnKeys]

  if (savedState.rawRows && Object.keys(savedState.rawRows).length > 0) {
    rawRows.value = savedState.rawRows
    if (savedState.allData && Object.keys(savedState.allData).length > 0) {
      allData.value = reviveSavedData(savedState.allData)
    } else {
      const nextData = {}
      for (const [sheetName, rows] of Object.entries(savedState.rawRows)) {
        nextData[sheetName] = parseSheetRows(rows, sheetName)
      }
      allData.value = nextData
    }
    currentSheet.value = savedState.currentSheet ?? Object.keys(allData.value)[0] ?? ''
    currentPeriods.value = reviveSavedPeriods(savedState)
    return
  }

  if (workbookFile.value instanceof Blob) {
    const buffer = await workbookFile.value.arrayBuffer()
    applyWorkbookData(buffer, fileMeta.value)
    currentSheet.value = savedState.currentSheet ?? employeeNames.value[0] ?? ''
    currentPeriods.value = reviveSavedPeriods(savedState)
    return
  }

  if (savedState.workbookBuffer) {
    applyWorkbookData(savedState.workbookBuffer, fileMeta.value)
    workbookFile.value = new Blob([savedState.workbookBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
    currentSheet.value = savedState.currentSheet ?? employeeNames.value[0] ?? ''
    currentPeriods.value = reviveSavedPeriods(savedState)
    await persistState()
    return
  }

  allData.value = reviveSavedData(savedState.allData ?? {})
  rawRows.value = savedState.rawRows ?? {}
  currentSheet.value = savedState.currentSheet ?? Object.keys(allData.value)[0] ?? ''
  currentPeriods.value = reviveSavedPeriods(savedState)
}

function reviveSavedData(savedData) {
  const revived = {}

  for (const [sheetName, rows] of Object.entries(savedData)) {
    revived[sheetName] = rows.map((row) => ({
      ...row,
      date: normalizeDate(row.date),
    }))
  }

  return revived
}

function cloneForStorage(value) {
  return structuredClone(toRaw(value))
}

function reviveSavedPeriods(savedState) {
  if (Array.isArray(savedState.currentPeriods)) {
    return savedState.currentPeriods
  }

  if (savedState.currentPeriod && savedState.currentPeriod !== 'all') {
    return [savedState.currentPeriod]
  }

  return []
}

function getErrorMessage(error) {
  if (error instanceof Error) {
    return error.message
  }

  return 'Unable to manage the saved workbook state.'
}
</script>

<template>
  <div class="min-h-screen bg-[radial-gradient(circle_at_top,_#eff6ff,_#f8fafc_45%,_#f1f5f9)] text-slate-900">
    <header class="sticky top-0 z-30 border-b border-slate-200/80 bg-white/90 backdrop-blur">
      <div class="flex w-full items-center gap-4 px-6 py-4 xl:px-10">
        <div>
          <div class="text-xs font-semibold uppercase tracking-[0.28em] text-sky-700">PMO Tracker</div>
          <h1 class="text-2xl font-semibold tracking-tight text-slate-950">
            Timesheet Dashboard
          </h1>
        </div>
        <div class="ml-auto flex flex-wrap items-center gap-3">
          <button
            class="inline-flex items-center rounded-full border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 shadow-sm transition hover:border-sky-300 hover:text-sky-700"
            type="button"
            @click="downloadSampleWorkbook"
          >
            Download sample.xlsx
          </button>
          <button
            class="inline-flex items-center rounded-full border border-sky-200 bg-sky-600 px-4 py-2 text-sm font-semibold text-white shadow-sm transition hover:bg-sky-700"
            type="button"
            @click="triggerImport"
          >
            Import Excel
          </button>
          <button
            v-if="hasData"
            class="inline-flex items-center rounded-full border border-emerald-200 bg-emerald-600 px-4 py-2 text-sm font-semibold text-white shadow-sm transition hover:bg-emerald-700"
            type="button"
            @click="exportWorkbook"
          >
            Export XLSX
          </button>
          <button
            v-if="hasData"
            class="inline-flex items-center rounded-full border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 shadow-sm transition hover:border-rose-300 hover:text-rose-700"
            type="button"
            @click="clearSavedData"
          >
            Clear workbook data
          </button>
        </div>
      </div>
    </header>

    <input
      ref="fileInput"
      accept=".xlsx,.xls"
      class="hidden"
      type="file"
      @change="onFileChange"
    >

    <main class="w-full px-4 py-8 sm:px-6 xl:px-10">
      <section
        v-if="!isHydrating && persistenceError"
        class="mb-6 rounded-[1.25rem] border border-rose-200 bg-rose-50 px-5 py-4 text-sm text-rose-800"
      >
        Local save error: {{ persistenceError }}
      </section>

      <section
        v-if="!isHydrating && importReport"
        class="mb-6 rounded-[1.5rem] border px-5 py-4 shadow-sm"
        :class="importReport.level === 'error'
          ? 'border-rose-200 bg-rose-50 text-rose-800'
          : importReport.level === 'warning'
            ? 'border-amber-200 bg-amber-50 text-amber-900'
            : 'border-emerald-200 bg-emerald-50 text-emerald-800'"
      >
        <div class="text-sm font-semibold">{{ importReport.summary }}</div>
        <ul v-if="importReport.details.length > 0" class="mt-3 space-y-1 text-sm">
          <li v-for="(detail, index) in importReport.details" :key="`${index}-${detail}`">• {{ detail }}</li>
        </ul>
      </section>

      <section
        v-if="!isHydrating"
        class="mb-6 rounded-[1.5rem] border border-slate-200 bg-white/90 p-5 shadow-sm"
      >
        <div class="flex flex-wrap items-start gap-4">
          <div>
            <div class="text-xs font-semibold uppercase tracking-[0.24em] text-sky-700">Approved sheet names</div>
            <h2 class="mt-2 text-xl font-semibold tracking-tight text-slate-950">Manage who can be imported</h2>
            <p class="mt-2 max-w-3xl text-sm leading-6 text-slate-600">
              Add the exact sheet names you allow in the dashboard. Imports only accept approved names,
              close typos are blocked, and duplicate dates for the same person are skipped.
            </p>
          </div>
          <form class="ml-auto flex w-full max-w-xl flex-col gap-3 sm:flex-row" @submit.prevent="addManagedEmployee">
            <input
              v-model="newEmployeeName"
              class="min-w-0 flex-1 rounded-full border border-slate-300 bg-white px-4 py-2 text-sm text-slate-700 outline-none transition focus:border-sky-400 focus:ring-4 focus:ring-sky-100"
              placeholder="Add approved sheet name"
              type="text"
            >
            <button
              class="inline-flex items-center justify-center rounded-full border border-sky-200 bg-sky-600 px-4 py-2 text-sm font-semibold text-white shadow-sm transition hover:bg-sky-700"
              type="submit"
            >
              Add name
            </button>
          </form>
        </div>
        <div
          v-if="nameManagerError"
          class="mt-4 rounded-2xl border border-rose-200 bg-rose-50 px-4 py-3 text-sm text-rose-800"
        >
          {{ nameManagerError }}
        </div>
        <div
          v-if="sortedManagedEmployees.length === 0"
          class="mt-4 rounded-2xl border border-dashed border-slate-300 bg-slate-50 px-4 py-5 text-sm text-slate-600"
        >
          No approved names yet. Add the employee sheet names here before importing any workbook.
        </div>
        <div v-else class="mt-4 flex flex-wrap gap-2">
          <div
            v-for="name in sortedManagedEmployees"
            :key="name"
            class="inline-flex items-center gap-2 rounded-full border border-slate-200 bg-slate-50 px-3 py-2 text-sm text-slate-700"
          >
            <span class="font-medium">{{ name }}</span>
            <button
              class="rounded-full bg-white px-2 py-0.5 text-xs font-semibold text-rose-700 ring-1 ring-rose-200 transition hover:bg-rose-50"
              type="button"
              @click="removeManagedEmployee(name)"
            >
              Remove
            </button>
          </div>
        </div>
      </section>

      <section
        v-if="isHydrating"
        class="mx-auto max-w-5xl rounded-[2rem] border border-slate-200 bg-white/90 p-10 shadow-[0_24px_80px_-48px_rgba(15,23,42,0.45)]"
      >
        <div class="rounded-[1.5rem] border border-slate-200 bg-slate-50/80 p-12 text-center">
          <div class="text-sm font-semibold uppercase tracking-[0.24em] text-sky-700">Restoring session</div>
          <h2 class="mt-4 text-3xl font-semibold tracking-tight text-slate-950">
            Reloading your saved workbook
          </h2>
          <p class="mx-auto mt-4 max-w-2xl text-sm leading-7 text-slate-600">
            The dashboard is restoring the last imported Excel file from IndexedDB.
          </p>
        </div>
      </section>

      <section
        v-else-if="!hasData"
        class="mx-auto max-w-5xl rounded-[2rem] border border-slate-200 bg-white/90 p-10 shadow-[0_24px_80px_-48px_rgba(15,23,42,0.45)]"
      >
        <div
          class="rounded-[1.5rem] border-2 border-dashed p-12 text-center transition"
          :class="dragOver ? 'border-sky-400 bg-sky-50' : 'border-slate-300 bg-slate-50/70'"
          @click="triggerImport"
          @dragover.prevent="dragOver = true"
          @dragleave="dragOver = false"
          @drop.prevent="onDrop"
        >
          <div class="mx-auto mb-6 flex h-16 w-16 items-center justify-center rounded-2xl bg-sky-100 text-sky-700">
            <svg aria-hidden="true" class="h-8 w-8" fill="none" stroke="currentColor" stroke-width="1.8" viewBox="0 0 24 24">
              <path d="M12 16V5m0 0 4 4m-4-4-4 4" stroke-linecap="round" stroke-linejoin="round" />
              <path d="M5 15v3a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2v-3" stroke-linecap="round" stroke-linejoin="round" />
            </svg>
          </div>
          <h2 class="text-3xl font-semibold tracking-tight text-slate-950">
            Import your timesheet workbook
          </h2>
          <p class="mx-auto mt-4 max-w-2xl text-sm leading-7 text-slate-600">
            Drop an Excel file here or click to browse. Each worksheet should be named after the
            approved employee sheet name. Unapproved sheets or typo names are skipped, and duplicate
            dates for the same employee are blocked.
          </p>
          <div class="mt-8 flex flex-wrap justify-center gap-3 text-xs font-medium text-slate-600">
            <span class="rounded-full border border-slate-200 bg-white px-4 py-2">Multi-sheet import</span>
            <span class="rounded-full border border-slate-200 bg-white px-4 py-2">Sat-Fri pay periods</span>
            <span class="rounded-full border border-slate-200 bg-white px-4 py-2">Approved OT editing</span>
            <span class="rounded-full border border-slate-200 bg-white px-4 py-2">IndexedDB persistence</span>
          </div>
        </div>
      </section>

      <section v-else class="space-y-6">
        <div class="rounded-[1.5rem] border border-slate-200 bg-white/90 p-5 shadow-sm">
          <div class="flex flex-wrap items-center gap-3">
            <div class="rounded-full bg-sky-100 px-3 py-1 text-xs font-semibold uppercase tracking-[0.22em] text-sky-700">
              Imported file
            </div>
            <div class="text-sm font-semibold text-slate-900">{{ fileMeta?.name }}</div>
            <div class="text-sm text-slate-500">
              {{ employeeNames.length }} employees ·
              {{ totalRecords }} records
            </div>
            <div class="ml-auto text-sm text-slate-500">
              Saved {{ new Date(fileMeta.importedAt).toLocaleString('en-AU') }}
            </div>
          </div>
        </div>

        <section class="rounded-[1.5rem] border border-slate-200 bg-white/90 shadow-sm">
          <div class="flex flex-wrap items-center gap-3 border-b border-slate-200 px-5 py-4">
            <div>
              <div class="text-xs font-semibold uppercase tracking-[0.24em] text-sky-700">Team summary</div>
              <div class="text-base text-slate-500">Quickly switch employees and spot approvals that still need PMO action.</div>
            </div>
            <button
              class="rounded-full border px-4 py-2 text-sm font-medium transition"
              :class="isViewingAllEmployees
                ? 'border-sky-200 bg-sky-600 text-white'
                : 'border-slate-200 bg-white text-slate-700 hover:border-sky-300 hover:text-sky-700'"
              type="button"
              @click="selectAllSheets"
            >
              {{ isViewingAllEmployees ? 'Viewing all' : 'Show all' }}
            </button>
            <button
              class="rounded-full border border-emerald-200 bg-emerald-600 px-4 py-2 text-sm font-semibold text-white shadow-sm transition hover:bg-emerald-700"
              type="button"
              @click="exportTeamSummaryWorkbook"
            >
              Export summary
            </button>
            <label class="ml-auto w-full max-w-sm sm:w-auto">
              <span class="sr-only">Search employee</span>
              <input
                v-model="employeeSearch"
                class="w-full rounded-full border border-slate-300 bg-white px-4 py-2 text-sm text-slate-700 outline-none transition focus:border-sky-400 focus:ring-4 focus:ring-sky-100"
                placeholder="Search employee or sheet name"
                type="text"
              >
            </label>
          </div>
          <div class="grid gap-4 border-b border-slate-200 px-5 py-4 md:grid-cols-4">
            <article class="rounded-[1.25rem] bg-slate-50 p-4">
              <div class="text-xs font-semibold uppercase tracking-[0.22em] text-slate-500">Employees</div>
              <div class="mt-2 text-2xl font-semibold text-slate-950">{{ employeeNames.length }}</div>
              <p class="mt-1 text-sm text-slate-500">{{ filteredEmployeeSummaries.length }} visible</p>
            </article>
            <article class="rounded-[1.25rem] bg-slate-50 p-4">
              <div class="text-xs font-semibold uppercase tracking-[0.22em] text-slate-500">Records</div>
              <div class="mt-2 text-2xl font-semibold text-slate-950">{{ teamTotals.rowCount }}</div>
              <p class="mt-1 text-sm text-slate-500">{{ teamTotals.regularHours.toFixed(2) }} regular hrs</p>
            </article>
            <article class="rounded-[1.25rem] bg-amber-50 p-4">
              <div class="text-xs font-semibold uppercase tracking-[0.22em] text-amber-700">Submitted OT</div>
              <div class="mt-2 text-2xl font-semibold text-amber-900">
                {{ (teamTotals.submitted15 + teamTotals.submitted20).toFixed(2) }}
              </div>
              <p class="mt-1 text-sm text-amber-700">1.5x + 2.0x hrs</p>
            </article>
            <article class="rounded-[1.25rem] p-4" :class="teamTotals.pending > 0 ? 'bg-rose-50' : 'bg-emerald-50'">
              <div class="text-xs font-semibold uppercase tracking-[0.22em]" :class="teamTotals.pending > 0 ? 'text-rose-700' : 'text-emerald-700'">
                {{ teamTotals.pending > 0 ? 'Pending approvals' : 'PMO approvals complete' }}
              </div>
              <div class="mt-2 text-2xl font-semibold" :class="teamTotals.pending > 0 ? 'text-rose-900' : 'text-emerald-900'">
                {{ teamTotals.pending > 0 ? teamTotals.pending : (teamTotals.approved15 + teamTotals.approved20).toFixed(2) }}
              </div>
              <p class="mt-1 text-sm" :class="teamTotals.pending > 0 ? 'text-rose-700' : 'text-emerald-700'">
                {{ teamTotals.pending > 0 ? 'rows still need review' : 'approved OT hrs total' }}
              </p>
            </article>
          </div>
          <div class="border-b border-slate-200 px-5 py-4">
            <details class="group">
              <summary class="flex cursor-pointer list-none items-center justify-between gap-3 rounded-2xl bg-slate-50 px-4 py-3 text-base font-medium text-slate-700 transition hover:bg-slate-100">
                <span>Team summary columns</span>
                <span class="text-sm text-slate-500">{{ visibleTeamSummaryColumnCountLabel }}</span>
              </summary>
              <div class="mt-3 rounded-2xl border border-slate-200 bg-white p-4">
                <div class="mb-3 flex items-center justify-between gap-3">
                  <div class="text-sm text-slate-500">
                    Choose which summary columns to show.
                  </div>
                  <button
                    class="rounded-full border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 transition hover:border-slate-400"
                    type="button"
                    @click="showAllTeamSummaryColumns"
                  >
                    Show all
                  </button>
                </div>
                <div class="grid gap-3 sm:grid-cols-2 xl:grid-cols-4">
                  <label
                    v-for="column in teamSummaryColumnDefs"
                    :key="column.key"
                    class="flex items-center gap-3 rounded-xl border border-slate-200 px-3 py-3 text-sm text-slate-700"
                  >
                    <input
                      :checked="isTeamSummaryColumnVisible(column.key)"
                      class="h-4 w-4 rounded border-slate-300 text-sky-600 focus:ring-sky-500"
                      type="checkbox"
                      @change="toggleTeamSummaryColumnVisibility(column.key)"
                    >
                    <span>{{ column.label }}</span>
                  </label>
                </div>
              </div>
            </details>
          </div>
          <div class="overflow-x-auto">
            <table class="min-w-full text-left text-base">
              <thead class="bg-slate-50 text-slate-600">
                <tr>
                  <th
                    v-for="column in visibleTeamSummaryColumns"
                    :key="column.key"
                    class="px-4 py-3 font-semibold"
                    :class="[column.tone, column.key === 'employee' ? 'px-5' : '']"
                  >
                    {{ column.label }}
                  </th>
                  <th class="px-5 py-3 font-semibold text-right">Open</th>
                </tr>
              </thead>
              <tbody>
                <tr v-if="filteredEmployeeSummaries.length === 0">
                  <td class="px-5 py-10 text-center text-slate-500" :colspan="visibleTeamSummaryColumns.length + 1">
                    No employees match that search.
                  </td>
                </tr>
                <tr
                  v-for="employee in filteredEmployeeSummaries"
                  :key="employee.sheetName"
                  class="border-t border-slate-200"
                  :class="employee.sheetName === currentSheet ? 'bg-sky-50/70' : 'bg-white'"
                >
                  <td
                    v-for="column in visibleTeamSummaryColumns"
                    :key="column.key"
                    :class="column.cellClass"
                  >
                    <template v-if="column.key === 'employee'">
                      <div class="font-semibold text-slate-900">{{ employee.displayName }}</div>
                      <div class="text-sm uppercase tracking-[0.18em] text-slate-400">{{ employee.sheetName }}</div>
                    </template>
                    <span
                      v-else-if="column.key === 'pending'"
                      class="inline-flex rounded-full px-3 py-1 text-xs font-semibold"
                      :class="employee.pending > 0 ? 'bg-rose-100 text-rose-700' : 'bg-emerald-100 text-emerald-700'"
                    >
                      {{ employee.pending > 0 ? `${employee.pending} pending` : 'Complete' }}
                    </span>
                    <template v-else>
                      {{ getTeamSummaryValue(employee, column.key) }}
                    </template>
                  </td>
                  <td class="px-5 py-4 text-right">
                    <button
                      class="rounded-full border px-4 py-2 text-sm font-medium transition"
                      :class="employee.sheetName === currentSheet
                        ? 'border-sky-200 bg-sky-600 text-white'
                        : 'border-slate-200 bg-white text-slate-700 hover:border-sky-300 hover:text-sky-700'"
                      type="button"
                      @click="selectSheet(employee.sheetName)"
                    >
                      {{ employee.sheetName === currentSheet ? 'Viewing' : 'Open' }}
                    </button>
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </section>

        <div>
          <div class="mb-3 flex flex-wrap items-center gap-3">
            <div>
              <div class="text-xs font-semibold uppercase tracking-[0.24em] text-slate-500">Selected employee</div>
              <div class="text-lg font-semibold text-slate-950">
                {{ isViewingAllEmployees ? 'All employees' : currentEmployeeSummary?.displayName ?? currentSheet }}
              </div>
            </div>
            <div class="text-base text-slate-500">
              {{ isViewingAllEmployees ? 'Showing records across every employee.' : 'Filter the detailed view by pay period.' }}
            </div>
          </div>
          <details class="max-w-md">
            <summary class="flex cursor-pointer list-none items-center justify-between gap-3 rounded-2xl border border-slate-200 bg-white px-4 py-3 text-base font-medium text-slate-700 shadow-sm transition hover:border-slate-300">
              <span>{{ selectedPeriodLabel }}</span>
              <span class="text-sm text-slate-500">{{ availablePeriods.length }} periods</span>
            </summary>
            <div class="mt-3 rounded-2xl border border-slate-200 bg-white p-4 shadow-sm">
              <div class="mb-3 flex items-center justify-between gap-3">
                <div class="text-sm text-slate-500">Select one or more pay periods.</div>
                <button
                  class="rounded-full border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 transition hover:border-slate-400"
                  type="button"
                  @click="clearPeriodSelection"
                >
                  All periods
                </button>
              </div>
              <div class="max-h-72 space-y-2 overflow-auto pr-1">
                <label
                  v-for="[periodKey, periodStart] in availablePeriods"
                  :key="periodKey"
                  class="flex items-center gap-3 rounded-xl border border-slate-200 px-3 py-3 text-sm text-slate-700"
                >
                  <input
                    :checked="isPeriodSelected(periodKey)"
                    class="h-4 w-4 rounded border-slate-300 text-sky-600 focus:ring-sky-500"
                    type="checkbox"
                    @change="togglePeriodSelection(periodKey)"
                  >
                  <span>{{ getPeriodLabel(periodStart) }}</span>
                </label>
              </div>
            </div>
          </details>
        </div>

        <div class="grid gap-4 md:grid-cols-2 xl:grid-cols-6">
          <article class="rounded-[1.5rem] border border-slate-200 bg-white p-5 shadow-sm">
            <div class="text-sm font-semibold uppercase tracking-[0.22em] text-slate-500">Days worked</div>
            <div class="mt-3 text-4xl font-semibold text-slate-950">{{ summary.daysWorked }}</div>
            <p class="mt-2 text-base text-slate-500">{{ filteredRows.length }} entries</p>
          </article>
          <article class="rounded-[1.5rem] border border-slate-200 bg-white p-5 shadow-sm">
            <div class="text-sm font-semibold uppercase tracking-[0.22em] text-slate-500">Regular hours</div>
            <div class="mt-3 text-4xl font-semibold text-slate-950">{{ summary.regularHours.toFixed(2) }}</div>
            <p class="mt-2 text-base text-slate-500">hrs</p>
          </article>
          <article class="rounded-[1.5rem] border border-amber-200 bg-amber-50/70 p-5 shadow-sm">
            <div class="text-sm font-semibold uppercase tracking-[0.22em] text-amber-700">OT 1.5x submitted</div>
            <div class="mt-3 text-4xl font-semibold text-amber-900">{{ summary.submitted15.toFixed(2) }}</div>
            <p class="mt-2 text-base text-amber-700">hrs</p>
          </article>
          <article class="rounded-[1.5rem] border border-emerald-200 bg-emerald-50/70 p-5 shadow-sm">
            <div class="text-sm font-semibold uppercase tracking-[0.22em] text-emerald-700">OT 1.5x approved</div>
            <div class="mt-3 text-4xl font-semibold text-emerald-900">{{ summary.approved15.toFixed(2) }}</div>
            <p class="mt-2 text-base text-emerald-700">by PMO</p>
          </article>
          <article class="rounded-[1.5rem] border border-amber-200 bg-amber-50/70 p-5 shadow-sm">
            <div class="text-sm font-semibold uppercase tracking-[0.22em] text-amber-700">OT 2.0x submitted</div>
            <div class="mt-3 text-4xl font-semibold text-amber-900">{{ summary.submitted20.toFixed(2) }}</div>
            <p class="mt-2 text-base text-amber-700">hrs</p>
          </article>
          <article class="rounded-[1.5rem] border p-5 shadow-sm" :class="summary.pending > 0 ? 'border-rose-200 bg-rose-50/70' : 'border-emerald-200 bg-emerald-50/70'">
            <div class="text-sm font-semibold uppercase tracking-[0.22em]" :class="summary.pending > 0 ? 'text-rose-700' : 'text-emerald-700'">
              {{ summary.pending > 0 ? 'Pending PMO' : 'OT 2.0x approved' }}
            </div>
            <div class="mt-3 text-4xl font-semibold" :class="summary.pending > 0 ? 'text-rose-900' : 'text-emerald-900'">
              {{ summary.pending > 0 ? summary.pending : summary.approved20.toFixed(2) }}
            </div>
            <p class="mt-2 text-base" :class="summary.pending > 0 ? 'text-rose-700' : 'text-emerald-700'">
              {{ summary.pending > 0 ? 'rows need approval' : 'by PMO' }}
            </p>
          </article>
        </div>

        <section class="rounded-[1.5rem] border border-slate-200 bg-white shadow-sm">
          <div class="flex flex-wrap items-center gap-3 border-b border-slate-200 px-5 py-4">
            <div class="text-base font-medium text-slate-700">{{ recordLabel }}</div>
            <div class="text-base text-slate-500">{{ selectedRowCount }} selected</div>
            <button
              class="rounded-full border px-4 py-2 text-sm font-medium transition"
              :class="selectedRowCount > 0 && !isViewingAllEmployees
                ? 'border-rose-200 bg-rose-50 text-rose-700 hover:bg-rose-100'
                : 'cursor-not-allowed border-slate-200 bg-slate-100 text-slate-400'"
              :disabled="selectedRowCount === 0 || isViewingAllEmployees"
              type="button"
              @click="deleteSelectedRows"
            >
              Delete selected
            </button>
            <div class="ml-auto text-sm font-medium text-slate-500">
              Amber = submitted OT · Green = approved OT
            </div>
          </div>
          <div
            v-if="rowDeleteReport"
            class="border-b px-5 py-3 text-sm"
            :class="rowDeleteReport.level === 'error'
              ? 'border-rose-200 bg-rose-50 text-rose-800'
              : 'border-emerald-200 bg-emerald-50 text-emerald-800'"
          >
            {{ rowDeleteReport.summary }}
          </div>
          <div class="border-b border-slate-200 px-5 py-4">
            <details class="group">
              <summary class="flex cursor-pointer list-none items-center justify-between gap-3 rounded-2xl bg-slate-50 px-4 py-3 text-base font-medium text-slate-700 transition hover:bg-slate-100">
                <span>Choose columns</span>
                <span class="text-sm text-slate-500">{{ visibleColumnCountLabel }}</span>
              </summary>
              <div class="mt-3 rounded-2xl border border-slate-200 bg-white p-4">
                <div class="mb-3 flex items-center justify-between gap-3">
                  <div class="text-sm text-slate-500">
                    Hide any columns you do not want to see. At least one data column stays visible.
                  </div>
                  <button
                    class="rounded-full border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 transition hover:border-slate-400"
                    type="button"
                    @click="showAllColumns"
                  >
                    Show all
                  </button>
                </div>
                <div class="grid gap-3 sm:grid-cols-2 xl:grid-cols-4">
                  <label
                    v-for="column in detailColumnDefs"
                    :key="column.key"
                    class="flex items-center gap-3 rounded-xl border border-slate-200 px-3 py-3 text-sm text-slate-700"
                  >
                    <input
                      :checked="isColumnVisible(column.key)"
                      class="h-4 w-4 rounded border-slate-300 text-sky-600 focus:ring-sky-500"
                      type="checkbox"
                      @change="toggleColumnVisibility(column.key)"
                    >
                    <span>{{ column.label }}</span>
                  </label>
                </div>
              </div>
            </details>
          </div>
          <div class="max-h-[70vh] overflow-auto">
            <table class="min-w-full w-max border-separate border-spacing-0 text-left text-base">
              <thead class="sticky top-0 z-10 bg-slate-100 text-slate-700">
                <tr>
                  <th class="px-4 py-3 font-semibold">
                    <input
                      :checked="allVisibleRowsSelected"
                      class="h-4 w-4 rounded border-slate-300 text-sky-600 focus:ring-sky-500"
                      type="checkbox"
                      @change="toggleSelectAllVisibleRows"
                    >
                  </th>
                  <th
                    v-for="column in visibleDetailColumns"
                    :key="column.key"
                    class="px-4 py-3 font-semibold"
                    :class="column.tone"
                  >
                    {{ column.label }}
                  </th>
                  <th class="px-4 py-3 font-semibold">Edit</th>
                </tr>
              </thead>
              <tbody>
                <tr v-if="filteredRows.length === 0">
                  <td class="px-4 py-16 text-center text-slate-500" :colspan="visibleDetailColumns.length + 2">
                    No records found for this period.
                  </td>
                </tr>
                <tr
                  v-for="row in filteredRows"
                  :key="getRowKey(row)"
                  class="border-t border-slate-200"
                  :class="isRowSelected(getRowKey(row))
                    ? 'bg-sky-50/70'
                    : mods[getRowKey(row)] ? 'bg-emerald-50/40' : 'bg-white'"
                >
                  <td class="px-4 py-3">
                    <input
                      :checked="isRowSelected(getRowKey(row))"
                      class="h-4 w-4 rounded border-slate-300 text-sky-600 focus:ring-sky-500"
                      type="checkbox"
                      @change="toggleRowSelection(getRowKey(row))"
                    >
                  </td>
                  <td
                    v-for="column in visibleDetailColumns"
                    :key="column.key"
                    :class="getColumnCellClass(row, column)"
                    :title="column.title ? getColumnValue(row, column.key) : undefined"
                  >
                    <span
                      v-if="column.key === 'type'"
                      class="rounded-full px-3 py-1 text-xs font-semibold ring-1"
                      :class="getTypeBadgeClass(row.type)"
                    >
                      {{ getColumnValue(row, column.key) }}
                    </span>
                    <span v-else class="block truncate">
                      {{ getColumnValue(row, column.key) }}
                    </span>
                  </td>
                  <td class="px-4 py-3">
                    <button
                      class="rounded-full border px-4 py-2 text-sm font-medium transition"
                      :class="mods[getRowKey(row)]
                        ? 'border-emerald-200 bg-emerald-100 text-emerald-800 hover:bg-emerald-200'
                        : 'border-slate-300 bg-white text-slate-700 hover:border-sky-300 hover:text-sky-700'"
                      type="button"
                      @click="openEdit(row)"
                    >
                      {{ mods[getRowKey(row)] ? 'Edited' : 'Edit' }}
                    </button>
                  </td>
                </tr>
              </tbody>
            </table>
          </div>
        </section>
      </section>
    </main>

    <div
      v-if="modalRow"
      class="fixed inset-0 z-40 flex items-center justify-center bg-slate-950/35 px-4 backdrop-blur-sm"
      @click.self="closeModal"
    >
      <div class="w-full max-w-2xl rounded-[1.75rem] border border-slate-200 bg-white shadow-[0_24px_80px_-40px_rgba(15,23,42,0.45)]">
        <div class="flex items-center justify-between border-b border-slate-200 px-6 py-5">
          <div>
            <div class="text-xs font-semibold uppercase tracking-[0.24em] text-slate-500">PMO approval</div>
            <h2 class="mt-1 text-2xl font-semibold tracking-tight text-slate-950">
              Edit approved overtime
            </h2>
          </div>
          <button
            class="rounded-full border border-slate-200 px-3 py-2 text-sm font-medium text-slate-600 transition hover:border-slate-300 hover:text-slate-900"
            type="button"
            @click="closeModal"
          >
            Close
          </button>
        </div>
        <div class="space-y-6 px-6 py-6">
          <div class="rounded-2xl bg-slate-50 p-4 text-sm leading-6 text-slate-600">
            {{ modalMeta }}
          </div>

          <div class="grid gap-4 md:grid-cols-2">
            <label class="block">
              <span class="mb-2 block text-xs font-semibold uppercase tracking-[0.2em] text-slate-500">
                OT 1.5x submitted
              </span>
              <input
                :value="modalRow?.ot15 || ''"
                class="w-full rounded-2xl border border-slate-200 bg-slate-100 px-4 py-3 text-base text-slate-500"
                readonly
                type="number"
              >
            </label>
            <label class="block">
              <span class="mb-2 block text-xs font-semibold uppercase tracking-[0.2em] text-slate-500">
                OT 2.0x submitted
              </span>
              <input
                :value="modalRow?.ot20 || ''"
                class="w-full rounded-2xl border border-slate-200 bg-slate-100 px-4 py-3 text-base text-slate-500"
                readonly
                type="number"
              >
            </label>
          </div>

          <div class="grid gap-4 md:grid-cols-2">
            <label class="block">
              <span class="mb-2 block text-xs font-semibold uppercase tracking-[0.2em] text-slate-500">
                Approved OT 1.5x
              </span>
              <input
                v-model="editForm.a15"
                class="w-full rounded-2xl border border-slate-200 bg-white px-4 py-3 text-base text-slate-900 outline-none transition focus:border-sky-400 focus:ring-4 focus:ring-sky-100"
                min="0"
                step="0.5"
                type="number"
              >
              <p class="mt-2 text-sm" :class="getDiffLabel(modalRow.ot15, editForm.a15).tone">
                {{ getDiffLabel(modalRow.ot15, editForm.a15).text }}
              </p>
            </label>
            <label class="block">
              <span class="mb-2 block text-xs font-semibold uppercase tracking-[0.2em] text-slate-500">
                Approved OT 2.0x
              </span>
              <input
                v-model="editForm.a20"
                class="w-full rounded-2xl border border-slate-200 bg-white px-4 py-3 text-base text-slate-900 outline-none transition focus:border-sky-400 focus:ring-4 focus:ring-sky-100"
                min="0"
                step="0.5"
                type="number"
              >
              <p class="mt-2 text-sm" :class="getDiffLabel(modalRow.ot20, editForm.a20).tone">
                {{ getDiffLabel(modalRow.ot20, editForm.a20).text }}
              </p>
            </label>
          </div>
        </div>
        <div class="flex justify-end gap-3 border-t border-slate-200 px-6 py-5">
          <button
            class="rounded-full border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 transition hover:border-slate-400"
            type="button"
            @click="closeModal"
          >
            Cancel
          </button>
          <button
            class="rounded-full border border-emerald-200 bg-emerald-600 px-4 py-2 text-sm font-semibold text-white transition hover:bg-emerald-700"
            type="button"
            @click="saveEdit"
          >
            Save approved OT
          </button>
        </div>
      </div>
    </div>
  </div>
</template>
