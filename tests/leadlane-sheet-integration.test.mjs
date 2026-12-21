import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { existsSync, readFileSync } from 'node:fs'
import { test } from 'node:test'
import vm from 'node:vm'
import { setupSurvey, lead, outcomes, workbookId } from './helpers/survey-script.mjs'

// Uses the real sibling build when available; never changes that project.
const leadlaneFile = new URL('../../Leads_Tracker/apps-script/build/Code.gs', import.meta.url)
test('real Leadlane reads a survey-created lead from Sheets and never writes lead data', {
  skip: !existsSync(leadlaneFile) && 'Leadlane sibling build is not available',
}, () => {
  const token = 'a'.repeat(64)
  const digest = (text) => createHash('sha256').update(text).digest()
  const cache = new Map([[
    'session:' + digest(token).toString('hex'),
    JSON.stringify({ agentId: lead.agentId, version: 2, expiresAt: new Date(Date.now() + 60000).toISOString() }),
  ]])
  const properties = {
    ['leadlane-password:' + workbookId + ':' + lead.agentId]: JSON.stringify([
      { version: 2, hash: 'scrypt$16384$8$5$' + '0'.repeat(32) + '$' + '0'.repeat(64) },
    ]),
  }
  const setup = setupSurvey({
    PropertiesService: { getScriptProperties: () => ({
      getProperty: (key) => properties[key] ?? null, getProperties: () => ({ ...properties }),
    }) },
    CacheService: { getScriptCache: () => ({
      get: (key) => cache.get(key) ?? null,
      put: (key, value) => cache.set(key, value), remove: (key) => cache.delete(key),
    }) },
    TextEncoder, TextDecoder, Uint8Array,
  })
  const { context, post, sheet, writes, makeSheet } = setup
  context.Utilities.computeDigest = (_algorithm, text) => Array.from(digest(text))
  context.Utilities.DigestAlgorithm = { SHA_256: 'SHA_256' }
  context.Utilities.Charset = { UTF_8: 'UTF-8' }
  // Only load the namespace implementation; Code.gs owns the single dispatcher.
  const bundle = readFileSync(leadlaneFile, 'utf8')
  vm.runInContext(bundle.slice(bundle.indexOf('var LeadlaneScript =')), context)
  makeSheet('Login and Password', [
    ['Agent ID', 'Role', 'Status', 'Password', 'Password Version', 'Created At', 'Updated At'],
    [lead.agentId, 'agent', 'active', 'Local-test-password-only', 2, '', ''],
  ], 1362473294)
  makeSheet('Roadshow Analytics', [
    ['Agent ID', 'Agent Name', 'Total Leads Collected', 'Roadshow Attended', 'Survey'],
    [lead.agentId, lead.agentName, 1, lead.roadshowLocation, 'GE General Form'],
  ], 1522753025)
  const { submissionId } = post({ ...lead, ...outcomes, action: 'submit', onTheSpotCloseCase: 'Yes', anp: '1000.25' })
  assert.ok(submissionId)
  assert.equal(writes.length, 1, 'The complete survey is persisted in one write')
  const stored = JSON.stringify(sheet.data)
  const writeCount = writes.length
  const lookup = () => post({ action: 'lookup', token }, '')
  const result = lookup()
  assert.equal(result.ok, true, JSON.stringify(result))
  assert.equal(result.data.leads.length, 1)
  assert.equal(result.data.leads[0].submissionId, submissionId)
  assert.equal(result.data.leads[0].source, 'GE General Form')
  assert.equal(result.data.leads[0].name, lead.fullName)
  assert.equal(result.data.leads[0].closed, 'yes')
  assert.equal(result.data.summary.anp, 1000.25)
  assert.equal(writes.length, writeCount)
  assert.equal(JSON.stringify(sheet.data), stored)
  // An edit in Sheets is visible on the next lookup: no second lead store.
  sheet.data[1][3] = 'Updated directly in Sheets'
  assert.equal(lookup().data.leads[0].name, 'Updated directly in Sheets')
  assert.equal(writes.length, writeCount)
})
