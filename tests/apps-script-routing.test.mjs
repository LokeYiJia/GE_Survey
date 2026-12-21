import assert from 'node:assert/strict'
import { test } from 'node:test'
import { setupSurvey, lead, outcomes } from './helpers/survey-script.mjs'
import { onRequest } from '../functions/api/submit-lead.js'

test('Leadlane retains account/lookup requests; survey actions cannot reach it', () => {
  const { context, post } = setupSurvey({ LeadlaneScript: {
    handlePost: () => ({ text: JSON.stringify({ ok: true }) }),
    handleGet: () => 'Leadlane health',
  } })
  assert.deepEqual(post({ action: 'lookup' }, ''), { ok: true })
  assert.equal(context.doGet(), 'Leadlane health')
  assert.equal(post(lead, '').success, true)
  assert.equal(post({ action: 'create' }, 'unknown').success, false)
  const health = JSON.parse(context.doGet({ parameter: { route: 'general' } }).text)
  assert.equal(health.success, true)
  assert.equal(health.destinationSheet, 'GE General Form')
  assert.equal(health.build, '2026-12-21-single-submit-v8')
})

test('combined submission writes one complete row and never scans existing Submission IDs', () => {
  const { context, post, sheet, writes } = setupSurvey({ LeadlaneScript: {
    handlePost() { assert.fail('Survey reached Leadlane') },
  } })
  const getRange = sheet.getRange.bind(sheet)
  const reads = []
  sheet.getRange = (row, column, height = 1, width = 1) => {
    assert.ok(!(row === 2 && column === 23), 'Combined submit must not search the ID column')
    const range = getRange(row, column, height, width)
    const getValues = range.getValues
    range.getValues = () => { reads.push([row, column, height, width]); return getValues() }
    return range
  }
  const result = post({ ...lead, ...outcomes, action: 'submit', onTheSpotCloseCase: 'Yes', anp: '1250.50' }, '')
  assert.equal(result.success, true)
  assert.equal(sheet.data.length, 2)
  assert.equal(writes.length, 1)
  assert.equal(sheet.data[1].length, 24)
  assert.equal(sheet.data[1][9], '')
  assert.deepEqual(sheet.data[1].slice(17, 21), ['Yes', 'Yes', 'Yes', 1250.5])
  assert.equal(sheet.data[1][21], '2026-12-04 12:00:00')
  assert.equal(sheet.data[1][22], result.submissionId)
  assert.deepEqual(reads, [[2, 18, 1, 6]])
  assert.equal(context.LockService.getScriptLock().hasLock(), false)
})

test('incomplete combined submissions fail without writing a partial row', () => {
  const { post, sheet, writes } = setupSurvey()
  for (const body of [
    { ...lead, action: 'submit' },
    { ...lead, ...outcomes, action: 'submit', onTheSpotCloseCase: 'Yes', anp: '' },
    { ...lead, ...outcomes, action: 'submit', potentialFollowUp: 'Maybe' },
  ]) {
    assert.equal(post(body).success, false)
  }
  assert.equal(sheet.data.length, 1)
  assert.equal(writes.length, 0)
})

test('combined submissions retain separate rows and IDs while holding the write lock', () => {
  const { context, post, sheet, writes } = setupSurvey()
  let id = 1
  context.Utilities.getUuid = () => `123e4567-e89b-42d3-a456-${String(id++).padStart(12, '0')}`
  const getRange = sheet.getRange.bind(sheet)
  sheet.getRange = (...args) => {
    const range = getRange(...args)
    const setValues = range.setValues
    range.setValues = (values) => {
      assert.equal(context.LockService.getScriptLock().hasLock(), true)
      return setValues(values)
    }
    return range
  }
  const first = post({ ...lead, ...outcomes, action: 'submit', fullName: 'First Lead' })
  const second = post({ ...lead, ...outcomes, action: 'submit', fullName: 'Second Lead' })
  assert.equal(first.success, true)
  assert.equal(second.success, true)
  assert.notEqual(first.submissionId, second.submissionId)
  assert.equal(sheet.data[1][3], 'First Lead')
  assert.equal(sheet.data[2][3], 'Second Lead')
  assert.equal(writes.length, 2)
})

test('first Submit persists all 24 columns; popup updates only the same row', () => {
  const { post, sheet, writes } = setupSurvey({ LeadlaneScript: {
    handlePost() { assert.fail('Survey reached Leadlane') },
  } })
  const { submissionId } = post(lead)
  assert.ok(submissionId)
  assert.equal(sheet.data.length, 2)
  assert.equal(sheet.data[1].length, 24)
  assert.equal(sheet.data[1][4], '01112345678')
  assert.equal(sheet.data[1][5], '0123')
  assert.equal(sheet.data[1][7], '0012048')
  assert.equal(sheet.data[1][9], '')
  assert.equal(sheet.data[1][21], '2026-12-04 12:00:00')
  assert.equal(sheet.data[1][22], submissionId)
  const before = sheet.data[1].slice()
  assert.equal(post({ ...outcomes, submissionId }).success, true)
  assert.deepEqual(sheet.data[1].slice(17, 21), ['Yes', 'Yes', 'No', ''])
  assert.deepEqual(sheet.data[1].slice(0, 17), before.slice(0, 17))
  assert.deepEqual(sheet.data[1].slice(21), before.slice(21))
  assert.equal(post({ ...outcomes, submissionId }).success, true)
  assert.equal(writes.length, 2, 'A duplicate completion is a no-op')
  assert.equal(sheet.data.length, 2)
})

test('finds moved rows and normalizes ID whitespace/case without relying on row numbers', () => {
  const { post, sheet } = setupSurvey()
  const { submissionId } = post(lead)
  sheet.data.splice(1, 0, Array(24).fill(''))
  sheet.data[2][22] = ' ' + submissionId.toUpperCase() + ' '
  assert.equal(post({ ...outcomes, submissionId }).success, true)
  assert.equal(sheet.data[2][17], 'Yes')
  assert.equal(sheet.data[1][17], '')
})

test('missing or duplicate IDs cannot create or update unrelated rows', () => {
  const { post, sheet, writes } = setupSurvey()
  const { submissionId } = post(lead)
  assert.equal(post({ ...outcomes, submissionId: '99999999-9999-4999-8999-999999999999' }).success, false)
  assert.equal(writes.length, 1)
  sheet.data.push(sheet.data[1].slice())
  assert.match(post({ ...outcomes, submissionId }).error, /Duplicate Submission ID/)
  assert.equal(writes.length, 1)
})

test('headers and ANP are checked before writing', () => {
  const { post, sheet, writes } = setupSurvey()
  const { submissionId } = post(lead)
  assert.equal(post({ ...outcomes, submissionId, onTheSpotCloseCase: 'Yes', anp: '' }).success, false)
  assert.equal(writes.length, 1)
  assert.equal(post({ ...outcomes, submissionId, onTheSpotCloseCase: 'Yes', anp: '1500.25' }).success, true)
  assert.equal(sheet.data[1][20], 1500.25)
  sheet.data[0][22] = 'Incorrect Header'
  assert.match(post(lead).error, /Sheet header mismatch/)
  assert.equal(writes.length, 2)
})

test('typed currency ANP is verified by its raw number rather than its display format', () => {
  const { post, sheet, writes } = setupSurvey()
  const { submissionId } = post(lead)
  const getRange = sheet.getRange.bind(sheet)
  sheet.getRange = (row, column, height, width) => {
    const range = getRange(row, column, height, width)
    if (column === 18 && width === 4) {
      range.getDisplayValues = () => [['Yes', 'Yes', 'Yes', 'RM 1,500.50']]
    }
    return range
  }
  const completed = { ...outcomes, submissionId, onTheSpotCloseCase: 'Yes', anp: '1500.50' }
  assert.equal(post(completed).success, true)
  assert.equal(sheet.data[1][20], 1500.5)
  assert.equal(post(completed).success, true)
  assert.equal(writes.length, 2)
})

test('already emailed rows cannot silently change; identical retry succeeds', () => {
  const { post, sheet } = setupSurvey()
  const { submissionId } = post(lead)
  post({ ...outcomes, submissionId })
  sheet.data[1][23] = '2026-12-04 12:00:00'
  assert.equal(post({ ...outcomes, submissionId }).success, true)
  assert.match(post({ ...outcomes, submissionId, potentialFollowUp: 'No' }).error, /already been emailed/)
})

test('create never reports success when Sheets did not persist the ID', () => {
  const { post, context, pending } = setupSurvey()
  context.SpreadsheetApp.flush = () => { pending.length = 0 }
  const result = post(lead)
  assert.equal(result.success, false)
  assert.equal(result.submissionId, undefined)
  assert.match(result.error, /Submission ID was not saved/)
})

test('timestamp uses Malaysia time and is preserved when the popup is completed', () => {
  const { context, post, sheet } = setupSurvey()
  context.Utilities.formatDate = (date, timeZone, format) => {
    assert.equal(timeZone, 'Asia/Kuala_Lumpur')
    assert.equal(format, 'yyyy-MM-dd HH:mm:ss')
    assert.ok(Number.isFinite(date.getTime()))
    return '2026-12-05 00:00:01'
  }
  const { submissionId } = post(lead)
  assert.ok(submissionId)
  assert.equal(sheet.data[1][21], '2026-12-05 00:00:01')
  assert.equal(post({ ...outcomes, submissionId }).success, true)
  assert.equal(sheet.data[1][21], '2026-12-05 00:00:01')
})

test('a missing saved timestamp cannot return a successful submission', () => {
  const { context, post, sheet } = setupSurvey()
  const flush = context.SpreadsheetApp.flush
  context.SpreadsheetApp.flush = () => {
    flush()
    if (sheet.data[1]) sheet.data[1][21] = ''
  }
  const result = post(lead)
  assert.equal(result.success, false)
  assert.match(result.error, /Submission Timestamp could not be verified/)
})

test('manual and daily reports send only completed unsent sheet rows and stamp the source', () => {
  const emails = []
  const { post, context, sheet, makeSheet } = setupSurvey({ MailApp: {
    getRemainingDailyQuota: () => 100,
    sendEmail: (email) => emails.push(email),
  } })
  const headers = sheet.data[0].slice()
  const second = makeSheet('Hospital Survey', [headers], 469143254)
  for (const [index, name] of ['GDG Form', 'Baby Fair Survey', 'Wedding Expo Survey'].entries()) {
    makeSheet(name, [headers], 100 + index)
  }
  const { submissionId } = post(lead)
  context.sendAgentReportsDaily()
  assert.equal(emails.length, 0, 'Incomplete popup must not be emailed')
  post({ ...outcomes, submissionId })
  second.data.push(sheet.data[1].slice())
  context.sendAgentReportsDaily()
  assert.equal(emails.length, 1)
  assert.equal(emails[0].to, lead.agentEmail)
  assert.match(emails[0].subject, /2 leads/)
  assert.ok(sheet.data[1][23])
  assert.ok(second.data[1][23])
  context.SpreadsheetApp.getUi = () => ({ alert() {}, ButtonSet: { OK: 'OK' } })
  context.sendAgentReports()
  assert.equal(emails.length, 1, 'Manual fallback must not resend stamped leads')
  post({ ...lead, ...outcomes, action: 'submit' })
  context.sendAgentReports()
  assert.equal(emails.length, 2, 'A single-submit row is immediately eligible for reporting')
  assert.ok(sheet.data[2][23])
})

test('Cloudflare combined submit persists a complete row through the Apps Script redirect', async (t) => {
  const { context, sheet, writes } = setupSurvey()
  const originalFetch = globalThis.fetch
  t.after(() => { globalThis.fetch = originalFetch })
  let redirectBody
  let posts = 0
  globalThis.fetch = async (url, options) => {
    if (new URL(url).hostname === 'script.googleusercontent.com') {
      assert.equal(options.method, 'GET')
      return new Response(redirectBody, { headers: { 'Content-Type': 'application/json' } })
    }
    posts++
    assert.equal(new URL(url).searchParams.get('route'), 'general')
    assert.equal(JSON.parse(options.body).action, 'submit')
    redirectBody = context.doPost({ parameter: { route: 'general' }, postData: { contents: options.body } }).text
    return new Response(null, { status: 302, headers: { Location: 'https://script.googleusercontent.com/test-result' } })
  }
  const response = await onRequest({
    request: new Request('https://survey.test/api/submit-lead', {
      method: 'POST', headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ ...lead, ...outcomes, action: 'submit', existingInsurancePlans: [], financialPriorities: [], consent: true }),
    }),
    env: { GOOGLE_SHEETS_WEBHOOK_URL: 'https://script.google.com/macros/s/test/exec' },
  })
  assert.equal(response.status, 200)
  const { submissionId } = await response.json()
  assert.equal(posts, 1)
  assert.equal(writes.length, 1)
  assert.equal(sheet.data.length, 2)
  assert.equal(sheet.data[1][22], submissionId)
  assert.deepEqual(sheet.data[1].slice(17, 21), ['Yes', 'Yes', 'No', ''])
})

test('Cloudflare create and complete reach the real Apps Script writer using Google redirect', async (t) => {
  const { context, sheet } = setupSurvey()
  const originalFetch = globalThis.fetch
  t.after(() => { globalThis.fetch = originalFetch })
  let redirectBody
  globalThis.fetch = async (url, options) => {
    if (new URL(url).hostname === 'script.googleusercontent.com') {
      assert.equal(options.method, 'GET')
      return new Response(redirectBody, { headers: { 'Content-Type': 'application/json' } })
    }
    assert.equal(new URL(url).searchParams.get('route'), 'general')
    redirectBody = context.doPost({ parameter: { route: 'general' }, postData: { contents: options.body } }).text
    return new Response(null, { status: 302, headers: { Location: 'https://script.googleusercontent.com/test-result' } })
  }
  const request = (body) => onRequest({
    request: new Request('https://survey.test/api/submit-lead', {
      method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body),
    }),
    env: { GOOGLE_SHEETS_WEBHOOK_URL: 'https://script.google.com/macros/s/test/exec' },
  })
  const created = await request({ ...lead, existingInsurancePlans: [], financialPriorities: [], consent: true })
  assert.equal(created.status, 200)
  const { submissionId } = await created.json()
  const completed = await request({ ...outcomes, submissionId })
  assert.equal(completed.status, 200)
  assert.equal(sheet.data.length, 2)
  assert.equal(sheet.data[1][22], submissionId)
  assert.equal(sheet.data[1][17], 'Yes')
})
