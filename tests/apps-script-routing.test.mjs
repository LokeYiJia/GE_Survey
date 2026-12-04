import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { test } from 'node:test'
import vm from 'node:vm'

const source = readFileSync(new URL('../google-apps-script/Code.gs', import.meta.url), 'utf8')

function loadScript(globals = {}) {
  const context = vm.createContext({
    console,
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput(text) {
        return { text, setMimeType() { return this } }
      },
    },
    ...globals,
  })
  vm.runInContext(source, context)
  return context
}

test('shared project preserves Leadlane requests and explicitly routes survey health', () => {
  const event = { postData: { contents: '{}' } }
  const context = loadScript({
    LeadlaneScript: {
      handlePost: (input) => { assert.equal(input, event); return 'leadlane POST' },
      handleGet: () => 'leadlane GET',
    },
  })
  assert.equal(context.doPost(event), 'leadlane POST')
  assert.equal(context.doGet(), 'leadlane GET')
  assert.equal(context.doPost({ parameter: { route: 'general' } }).text,
    JSON.stringify({ success: false, error: 'Missing request body' }))
  const health = JSON.parse(context.doGet({ parameter: { route: 'general' } }).text)
  assert.equal(health.service, 'GE Survey Lead Submission')
  assert.equal(health.build, '2026-12-04-survey-leadlane-router-v4')
})

test('unknown routes never fall through to Leadlane', () => {
  const context = loadScript({ LeadlaneScript: {
    handlePost() { assert.fail('Unexpected Leadlane call') },
    handleGet() { assert.fail('Unexpected Leadlane call') },
  } })
  const event = { parameter: { route: 'unknown' } }
  assert.equal(JSON.parse(context.doPost(event).text).success, false)
  assert.equal(JSON.parse(context.doGet(event).text).success, false)
})

test('survey route creates a row and completes the same row with Leadlane present', () => {
  const rows = []
  let headers
  const sheet = {
    getLastRow: () => rows.length + 1,
    appendRow: (row) => rows.push(Array.from(row)),
    getRange(row, column) {
      return {
        getDisplayValues: () => [headers],
        setNumberFormat() { return this },
        createTextFinder(id) {
          return {
            matchEntireCell() { return this },
            findNext() {
              const index = rows.findIndex((values) => values[column - 1] === id)
              return index < 0 ? null : { getRow: () => index + 2 }
            },
          }
        },
        setValues(values) {
          values[0].forEach((value, index) => { rows[row - 2][column - 1 + index] = value })
        },
      }
    },
  }
  const id = '123e4567-e89b-12d3-a456-426614174000'
  const context = loadScript({
    LeadlaneScript: { handlePost() { assert.fail('Survey reached Leadlane') } },
    SpreadsheetApp: { openById: () => ({ getSheetByName: () => sheet }) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    Utilities: { getUuid: () => id },
  })
  headers = vm.runInContext('Array.from(LEADS_GATHERING_CONFIG.expectedHeaders)', context)
  const submit = (body) => JSON.parse(context.doPost({
    parameter: { route: 'general' }, postData: { contents: JSON.stringify(body) },
  }).text)
  assert.equal(submit({ action: 'create', fullName: 'Test Person', gmName: '' }).submissionId, id)
  assert.equal(rows.length, 1)
  assert.equal(rows[0][3], 'Test Person')
  assert.equal(rows[0][9], '')
  assert.equal(submit({
    action: 'complete', submissionId: id,
    presentationDone: 'Yes', potentialFollowUp: 'No', onTheSpotCloseCase: 'No', anp: '',
  }).success, true)
  assert.equal(rows.length, 1)
  assert.deepEqual(rows[0].slice(17, 21), ['Yes', 'No', 'No', ''])
})
