import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import vm from 'node:vm'

const source = readFileSync(new URL('../../google-apps-script/Code.gs', import.meta.url), 'utf8')
export const workbookId = '1PWhuDutSTs1Bg2lirVozX75ToFkvvnQBhF0Lmethncw'

// Writes become visible only on flush, to catch early success/lock release.
export function setupSurvey(globals = {}) {
  const tabs = new Map()
  const writes = []
  const pending = []
  let locked = false
  const makeSheet = (name, data, id) => {
    let capacity = Math.max(1000, data.length)
    const sheet = {
      data, getName: () => name, getSheetId: () => id,
      getLastRow: () => data.length,
      getLastColumn: () => data[0]?.length || 0,
      getMaxRows: () => capacity,
      insertRowsAfter(after, count) { assert.equal(after, capacity); capacity += count },
      getRange(row, column, height = 1, width = 1) {
        assert.ok(row > 0 && column > 0 && row + height - 1 <= capacity)
        const range = {
          getValues: () => Array.from({ length: height }, (_, r) =>
            Array.from({ length: width }, (_, c) => data[row - 1 + r]?.[column - 1 + c] ?? '')),
          getDisplayValues: () => Array.from({ length: height }, (_, r) =>
            Array.from({ length: width }, (_, c) => String(data[row - 1 + r]?.[column - 1 + c] ?? ''))),
          setNumberFormat() { throw new Error("You can't set the number format of cells in a typed column.") },
          setValue(value) { return range.setValues([[value]]) },
          setValues(values) {
            assert.equal(values.length, height)
            assert.ok(row > 1, 'Header row must never be written')
            pending.push(() => {
              writes.push(name)
              values.forEach((cells, r) => {
                assert.equal(cells.length, width)
                data[row - 1 + r] ??= []
                cells.forEach((value, c) => {
                  // Sheets treats a leading apostrophe as a literal-text escape.
                  data[row - 1 + r][column - 1 + c] = typeof value === 'string' && value.startsWith("'")
                    ? value.slice(1) : value
                })
              })
            })
            return range
          },
        }
        return range
      },
    }
    tabs.set(name, sheet)
    return sheet
  }
  const context = vm.createContext({
    console: { error() {}, log() {} },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput(text) { return { text, setMimeType() { return this } } },
    },
    SpreadsheetApp: {
      openById(id) {
        assert.equal(id, workbookId)
        return {
          getSheetById: (id) => [...tabs.values()].find((sheet) => sheet.getSheetId() === id),
          getSheetByName: (name) => tabs.get(name),
        }
      },
      flush() { while (pending.length) pending.shift()() },
    },
    LockService: { getScriptLock: () => ({
      waitLock() { assert.equal(locked, false); locked = true },
      tryLock() { assert.equal(locked, false); locked = true; return true },
      hasLock: () => locked,
      releaseLock() { assert.equal(pending.length, 0, 'Flush pending writes before releasing the lock'); locked = false },
    }) },
    Utilities: { getUuid: () => '123e4567-e89b-12d3-a456-426614174000', formatDate: () => '2026-12-04 12:00:00' },
    Session: { getScriptTimeZone: () => 'Asia/Kuala_Lumpur' },
    ...globals,
  })
  vm.runInContext(source, context)
  const headers = Array.from(vm.runInContext('LEADS_GATHERING_CONFIG.expectedHeaders', context))
  const sheet = makeSheet('GE General Form', [headers], 1141860031)
  const post = (body, route = 'general') => JSON.parse(context.doPost({
    parameter: { route }, postData: { contents: JSON.stringify(body) },
  }).text)
  return { context, sheet, tabs, writes, makeSheet, post, pending }
}

export const lead = {
  action: 'create', date: '2026-12-04', roadshowLocation: 'BP Expo', roadshowState: 'Selangor',
  fullName: 'Test Person', mobileNumber: '01112345678', icLast4: '0123',
  agentName: 'Test Agent', agentId: '0012048', agentEmail: 'agent@example.test', gmName: '',
  existingInsurancePlans: '', financialPriorities: '',
}
export const outcomes = {
  action: 'complete', presentationDone: 'Yes', potentialFollowUp: 'Yes',
  onTheSpotCloseCase: 'No', anp: '',
}
