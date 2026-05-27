<script setup>
import { computed, onMounted, ref, toRaw } from 'vue'
import * as XLSX from 'xlsx'
import { clearDashboardState, loadDashboardState, saveDashboardState } from './lib/dashboard-db'

const approvedHeaders = { 10: 'Approved OT 1.5x', 11: 'Approved OT 2.0x' }

const fileInput = ref(null)
const allData = ref({})
const rawRows = ref({})
const fileMeta = ref(null)
const workbookFile = ref(null)
const mods = ref({})
const currentSheet = ref('')
const currentPeriod = ref('all')
const editKey = ref(null)
const modalRow = ref(null)
const editForm = ref({ a15: '', a20: '' })
const dragOver = ref(false)
const isHydrating = ref(true)
const persistenceError = ref('')

const employeeNames = computed(() => Object.keys(allData.value))

const filteredRows = computed(() => {
  const rows = allData.value[currentSheet.value] ?? []
  if (currentPeriod.value === 'all') {
    return rows
  }

  return rows.filter((row) => periodSat(row.date).toISOString() === currentPeriod.value)
})

const availablePeriods = computed(() => {
  const rows = allData.value[currentSheet.value] ?? []
  const map = new Map()

  for (const row of rows) {
    const start = periodSat(row.date)
    map.set(start.toISOString(), start)
  }

  return [...map.entries()].sort((a, b) => b[0].localeCompare(a[0]))
})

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

const editedCount = computed(() => Object.keys(mods.value).length)

const hasData = computed(() => employeeNames.value.length > 0)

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

function triggerImport() {
  fileInput.value?.click()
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
  const buffer = await file.arrayBuffer()
  applyWorkbookData(buffer, {
    name: file.name,
    size: file.size,
    importedAt: new Date().toISOString(),
  })
  workbookFile.value = file.slice(0, file.size, file.type || 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
  mods.value = {}
  currentPeriod.value = 'all'
  await persistState()
}

function applyWorkbookData(buffer, nextFileMeta) {
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: true })
  const nextData = {}
  const nextRawRows = {}

  for (const sheetName of workbook.SheetNames) {
    const worksheet = workbook.Sheets[sheetName]
    const rows = XLSX.utils.sheet_to_json(worksheet, { header: 1, defval: null })
    nextRawRows[sheetName] = rows
    nextData[sheetName] = parseSheetRows(rows, sheetName)
  }

  allData.value = nextData
  rawRows.value = nextRawRows
  currentSheet.value = workbook.SheetNames[0] ?? ''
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
  const date = value instanceof Date ? new Date(value) : new Date(value)
  if (Number.isNaN(date.getTime())) {
    return null
  }

  date.setHours(0, 0, 0, 0)
  return date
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
  return value > 0 ? value.toFixed(1) : '—'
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

function getNotes(row) {
  return [row.empNote, row.mgrNote ? `Mgr: ${row.mgrNote}` : ''].filter(Boolean).join(' · ')
}

function selectSheet(sheetName) {
  currentSheet.value = sheetName
  currentPeriod.value = 'all'
  void persistState()
}

function selectPeriod(periodKey) {
  currentPeriod.value = periodKey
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
    return { tone: 'text-emerald-700', text: `+${diff.toFixed(1)} above submitted` }
  }
  return { tone: 'text-rose-700', text: `${diff.toFixed(1)} below submitted` }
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

async function exportWorkbook() {
  if (!fileMeta.value) {
    return
  }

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

  const exportDate = new Date().toISOString().slice(0, 10)
  XLSX.writeFile(workbook, `Timesheet_PMO_${exportDate}.xlsx`)
}

async function clearSavedData() {
  try {
    await clearDashboardState()
    allData.value = {}
    rawRows.value = {}
    fileMeta.value = null
    workbookFile.value = null
    mods.value = {}
    currentSheet.value = ''
    currentPeriod.value = 'all'
    persistenceError.value = ''
    closeModal()
  } catch (error) {
    console.error('Failed to clear dashboard state', error)
    persistenceError.value = getErrorMessage(error)
  }
}

async function persistState() {
  if (isHydrating.value || !fileMeta.value) {
    return
  }

  try {
    await saveDashboardState({
      fileMeta: cloneForStorage(fileMeta.value),
      workbookFile: workbookFile.value,
      mods: cloneForStorage(mods.value),
      currentSheet: currentSheet.value,
      currentPeriod: currentPeriod.value,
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
  mods.value = savedState.mods ?? {}

  if (workbookFile.value instanceof Blob) {
    const buffer = await workbookFile.value.arrayBuffer()
    applyWorkbookData(buffer, fileMeta.value)
    currentSheet.value = savedState.currentSheet ?? employeeNames.value[0] ?? ''
    currentPeriod.value = savedState.currentPeriod ?? 'all'
    return
  }

  if (savedState.workbookBuffer) {
    applyWorkbookData(savedState.workbookBuffer, fileMeta.value)
    workbookFile.value = new Blob([savedState.workbookBuffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    })
    currentSheet.value = savedState.currentSheet ?? employeeNames.value[0] ?? ''
    currentPeriod.value = savedState.currentPeriod ?? 'all'
    await persistState()
    return
  }

  allData.value = reviveSavedData(savedState.allData ?? {})
  rawRows.value = savedState.rawRows ?? {}
  currentSheet.value = savedState.currentSheet ?? Object.keys(allData.value)[0] ?? ''
  currentPeriod.value = savedState.currentPeriod ?? 'all'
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
          <a
            class="inline-flex items-center rounded-full border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 shadow-sm transition hover:border-sky-300 hover:text-sky-700"
            href="/sample.xlsx"
            download
          >
            Download sample.xlsx
          </a>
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
            Clear saved data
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
            employee's last name. Imported workbook data and PMO approvals are saved in IndexedDB so
            the dashboard restores after refresh.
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
        <div
          v-if="persistenceError"
          class="rounded-[1.25rem] border border-rose-200 bg-rose-50 px-5 py-4 text-sm text-rose-800"
        >
          Local save error: {{ persistenceError }}
        </div>

        <div class="rounded-[1.5rem] border border-slate-200 bg-white/90 p-5 shadow-sm">
          <div class="flex flex-wrap items-center gap-3">
            <div class="rounded-full bg-sky-100 px-3 py-1 text-xs font-semibold uppercase tracking-[0.22em] text-sky-700">
              Imported file
            </div>
            <div class="text-sm font-semibold text-slate-900">{{ fileMeta?.name }}</div>
            <div class="text-sm text-slate-500">
              {{ employeeNames.length }} employees ·
              {{ Object.values(allData).reduce((sum, rows) => sum + rows.length, 0) }} records
            </div>
            <div class="ml-auto text-sm text-slate-500">
              Saved {{ new Date(fileMeta.importedAt).toLocaleString('en-AU') }}
            </div>
          </div>
        </div>

        <div class="overflow-x-auto">
          <div class="inline-flex min-w-full gap-2 rounded-full bg-white/80 p-2 shadow-sm ring-1 ring-slate-200">
            <button
              v-for="sheetName in employeeNames"
              :key="sheetName"
              class="rounded-full px-4 py-2 text-sm font-medium transition"
              :class="sheetName === currentSheet ? 'bg-sky-600 text-white shadow-sm' : 'text-slate-600 hover:bg-slate-100'"
              type="button"
              @click="selectSheet(sheetName)"
            >
              {{ sheetName }}
              <span class="ml-1 text-xs opacity-75">{{ allData[sheetName].length }}</span>
            </button>
          </div>
        </div>

        <div>
          <div class="mb-3 text-xs font-semibold uppercase tracking-[0.24em] text-slate-500">
            Pay period
          </div>
          <div class="flex flex-wrap gap-2">
            <button
              class="rounded-full border px-4 py-2 text-sm font-medium transition"
              :class="currentPeriod === 'all'
                ? 'border-sky-200 bg-sky-50 text-sky-700'
                : 'border-slate-200 bg-white text-slate-600 hover:border-slate-300 hover:text-slate-900'"
              type="button"
              @click="selectPeriod('all')"
            >
              All periods
            </button>
            <button
              v-for="[periodKey, periodStart] in availablePeriods"
              :key="periodKey"
              class="rounded-full border px-4 py-2 text-sm font-medium transition"
              :class="currentPeriod === periodKey
                ? 'border-sky-200 bg-sky-50 text-sky-700'
                : 'border-slate-200 bg-white text-slate-600 hover:border-slate-300 hover:text-slate-900'"
              type="button"
              @click="selectPeriod(periodKey)"
            >
              {{ getPeriodLabel(periodStart) }}
            </button>
          </div>
        </div>

        <div class="grid gap-4 md:grid-cols-2 xl:grid-cols-6">
          <article class="rounded-[1.5rem] border border-slate-200 bg-white p-5 shadow-sm">
            <div class="text-xs font-semibold uppercase tracking-[0.22em] text-slate-500">Days worked</div>
            <div class="mt-3 text-3xl font-semibold text-slate-950">{{ summary.daysWorked }}</div>
            <p class="mt-2 text-sm text-slate-500">{{ filteredRows.length }} entries</p>
          </article>
          <article class="rounded-[1.5rem] border border-slate-200 bg-white p-5 shadow-sm">
            <div class="text-xs font-semibold uppercase tracking-[0.22em] text-slate-500">Regular hours</div>
            <div class="mt-3 text-3xl font-semibold text-slate-950">{{ summary.regularHours.toFixed(1) }}</div>
            <p class="mt-2 text-sm text-slate-500">hrs</p>
          </article>
          <article class="rounded-[1.5rem] border border-amber-200 bg-amber-50/70 p-5 shadow-sm">
            <div class="text-xs font-semibold uppercase tracking-[0.22em] text-amber-700">OT 1.5x submitted</div>
            <div class="mt-3 text-3xl font-semibold text-amber-900">{{ summary.submitted15.toFixed(1) }}</div>
            <p class="mt-2 text-sm text-amber-700">hrs</p>
          </article>
          <article class="rounded-[1.5rem] border border-emerald-200 bg-emerald-50/70 p-5 shadow-sm">
            <div class="text-xs font-semibold uppercase tracking-[0.22em] text-emerald-700">OT 1.5x approved</div>
            <div class="mt-3 text-3xl font-semibold text-emerald-900">{{ summary.approved15.toFixed(1) }}</div>
            <p class="mt-2 text-sm text-emerald-700">by PMO</p>
          </article>
          <article class="rounded-[1.5rem] border border-amber-200 bg-amber-50/70 p-5 shadow-sm">
            <div class="text-xs font-semibold uppercase tracking-[0.22em] text-amber-700">OT 2.0x submitted</div>
            <div class="mt-3 text-3xl font-semibold text-amber-900">{{ summary.submitted20.toFixed(1) }}</div>
            <p class="mt-2 text-sm text-amber-700">hrs</p>
          </article>
          <article class="rounded-[1.5rem] border p-5 shadow-sm" :class="summary.pending > 0 ? 'border-rose-200 bg-rose-50/70' : 'border-emerald-200 bg-emerald-50/70'">
            <div class="text-xs font-semibold uppercase tracking-[0.22em]" :class="summary.pending > 0 ? 'text-rose-700' : 'text-emerald-700'">
              {{ summary.pending > 0 ? 'Pending PMO' : 'OT 2.0x approved' }}
            </div>
            <div class="mt-3 text-3xl font-semibold" :class="summary.pending > 0 ? 'text-rose-900' : 'text-emerald-900'">
              {{ summary.pending > 0 ? summary.pending : summary.approved20.toFixed(1) }}
            </div>
            <p class="mt-2 text-sm" :class="summary.pending > 0 ? 'text-rose-700' : 'text-emerald-700'">
              {{ summary.pending > 0 ? 'rows need approval' : 'by PMO' }}
            </p>
          </article>
        </div>

        <section class="rounded-[1.5rem] border border-slate-200 bg-white shadow-sm">
          <div class="flex flex-wrap items-center gap-3 border-b border-slate-200 px-5 py-4">
            <div class="text-sm font-medium text-slate-700">{{ recordLabel }}</div>
            <div class="ml-auto text-xs font-medium text-slate-500">
              Amber = submitted OT · Green = approved OT
            </div>
          </div>
          <div class="max-h-[70vh] overflow-auto">
            <table class="min-w-full border-separate border-spacing-0 text-left text-sm">
              <thead class="sticky top-0 z-10 bg-slate-100 text-slate-700">
                <tr>
                  <th class="px-4 py-3 font-semibold">Date</th>
                  <th class="px-4 py-3 font-semibold">Day</th>
                  <th class="px-4 py-3 font-semibold">Type</th>
                  <th class="px-4 py-3 font-semibold">In</th>
                  <th class="px-4 py-3 font-semibold">Out</th>
                  <th class="px-4 py-3 font-semibold">Shift hrs</th>
                  <th class="px-4 py-3 font-semibold">Reg hrs</th>
                  <th class="px-4 py-3 font-semibold text-amber-800">OT 1.5x sub</th>
                  <th class="px-4 py-3 font-semibold text-amber-800">OT 2.0x sub</th>
                  <th class="px-4 py-3 font-semibold text-emerald-800">OT 1.5x PMO</th>
                  <th class="px-4 py-3 font-semibold text-emerald-800">OT 2.0x PMO</th>
                  <th class="px-4 py-3 font-semibold">Shift type</th>
                  <th class="px-4 py-3 font-semibold">Site</th>
                  <th class="px-4 py-3 font-semibold">LAFHA</th>
                  <th class="px-4 py-3 font-semibold">Job no.</th>
                  <th class="px-4 py-3 font-semibold">Notes</th>
                  <th class="px-4 py-3 font-semibold">Edit</th>
                </tr>
              </thead>
              <tbody>
                <tr v-if="filteredRows.length === 0">
                  <td class="px-4 py-16 text-center text-slate-500" colspan="17">
                    No records found for this period.
                  </td>
                </tr>
                <tr
                  v-for="row in filteredRows"
                  :key="getRowKey(row)"
                  class="border-t border-slate-200"
                  :class="mods[getRowKey(row)] ? 'bg-emerald-50/40' : 'bg-white'"
                >
                  <td class="whitespace-nowrap px-4 py-3 font-mono text-slate-700">{{ formatShortDate(row.date) }}</td>
                  <td class="whitespace-nowrap px-4 py-3 text-slate-500">{{ formatWeekday(row.date) }}</td>
                  <td class="whitespace-nowrap px-4 py-3">
                    <span class="rounded-full px-3 py-1 text-xs font-semibold ring-1" :class="getTypeBadgeClass(row.type)">
                      {{ row.type || '—' }}
                    </span>
                  </td>
                  <td class="whitespace-nowrap px-4 py-3 font-mono text-slate-700">{{ row.in_ || '—' }}</td>
                  <td class="whitespace-nowrap px-4 py-3 font-mono text-slate-700">{{ row.out_ || '—' }}</td>
                  <td class="whitespace-nowrap px-4 py-3 font-mono text-slate-700">{{ row.shiftH || '—' }}</td>
                  <td class="whitespace-nowrap px-4 py-3 font-mono text-slate-700">{{ formatHours(row.regH) }}</td>
                  <td class="whitespace-nowrap px-4 py-3 font-mono" :class="row.ot15 > 0 ? 'font-semibold text-amber-700' : 'text-slate-400'">
                    {{ formatHours(row.ot15) }}
                  </td>
                  <td class="whitespace-nowrap px-4 py-3 font-mono" :class="row.ot20 > 0 ? 'font-semibold text-amber-700' : 'text-slate-400'">
                    {{ formatHours(row.ot20) }}
                  </td>
                  <td class="whitespace-nowrap px-4 py-3 font-mono" :class="getEffectiveApproval(row, 'a15') != null ? 'font-semibold text-emerald-700' : 'text-slate-400'">
                    {{ getEffectiveApproval(row, 'a15') != null ? getEffectiveApproval(row, 'a15').toFixed(1) : '—' }}
                  </td>
                  <td class="whitespace-nowrap px-4 py-3 font-mono" :class="getEffectiveApproval(row, 'a20') != null ? 'font-semibold text-emerald-700' : 'text-slate-400'">
                    {{ getEffectiveApproval(row, 'a20') != null ? getEffectiveApproval(row, 'a20').toFixed(1) : '—' }}
                  </td>
                  <td class="whitespace-nowrap px-4 py-3 text-slate-600">{{ row.shiftType || '—' }}</td>
                  <td class="whitespace-nowrap px-4 py-3 text-slate-700">{{ row.site || '—' }}</td>
                  <td class="whitespace-nowrap px-4 py-3 text-slate-600">{{ row.lafha || '—' }}</td>
                  <td class="whitespace-nowrap px-4 py-3 font-mono text-slate-600">{{ row.jobNo || '—' }}</td>
                  <td class="max-w-56 truncate px-4 py-3 text-slate-500" :title="getNotes(row)">
                    {{ getNotes(row) || '—' }}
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
