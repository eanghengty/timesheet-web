import { openDB } from 'idb'

const DB_NAME = 'timesheet-dashboard'
const STORE_NAME = 'dashboard-state'
const STATE_KEY = 'current'

let dbPromise

function getDb() {
  if (!dbPromise) {
    dbPromise = openDB(DB_NAME, 1, {
      upgrade(db) {
        if (!db.objectStoreNames.contains(STORE_NAME)) {
          db.createObjectStore(STORE_NAME)
        }
      },
    })
  }

  return dbPromise
}

export async function loadDashboardState() {
  const db = await getDb()
  return db.get(STORE_NAME, STATE_KEY)
}

export async function saveDashboardState(state) {
  const db = await getDb()
  return db.put(STORE_NAME, state, STATE_KEY)
}

export async function clearDashboardState() {
  const db = await getDb()
  return db.delete(STORE_NAME, STATE_KEY)
}
