import assert from 'node:assert/strict'
import { afterEach, test } from 'node:test'
import { onRequest } from '../functions/api/submit-lead.js'
import { ROADSHOW_LOCATIONS } from '../shared/roadshow-locations.js'

const originalFetch = globalThis.fetch
const env = {
  GOOGLE_SHEETS_WEBHOOK_URL: 'https://script.google.com/macros/s/test-deployment/exec',
}
const submissionId = '123e4567-e89b-12d3-a456-426614174000'

const validBody = {
  action: 'create',
  date: '2026-07-14',
  roadshowLocation: '  BP Expo  ',
  roadshowState: 'Kuala Lumpur',
  fullName: 'Test Person',
  mobileNumber: '+60 12 345 6789',
  icLast4: '1234',
  agentName: 'Test Agent',
  agentId: 'GE123',
  agentEmail: 'agent@example.com',
  gmName: 'Test GM',
  currentInsuranceCompany: '',
  ageBand: '25-34',
  maritalStatus: 'Single',
  employmentType: 'Salaried',
  monthlyPersonalIncome: 'RM3-6k',
  existingInsurancePlans: ['Medical Card'],
  financialPriorities: ['Build emergency fund'],
  consent: true,
}

const validCompletion = {
  action: 'complete',
  submissionId,
  presentationDone: 'Yes',
  potentialFollowUp: 'No',
  onTheSpotCloseCase: 'No',
  anp: '',
}

const validSubmission = {
  ...validBody,
  presentationDone: 'Yes',
  potentialFollowUp: 'No',
  onTheSpotCloseCase: 'No',
  anp: '',
  action: 'submit',
}

test('validates and forwards a complete survey in one submit request', async () => {
  const calls = []
  globalThis.fetch = async (url, options) => {
    calls.push({ url, payload: JSON.parse(options.body) })
    return Response.json({ success: true, submissionId })
  }
  const response = await onRequest({ request: post({ ...validSubmission, gmName: '' }), env })
  assert.equal(response.status, 200)
  assert.deepEqual(await response.json(), { success: true, submissionId })
  assert.equal(calls.length, 1)
  const { payload } = calls[0]
  assert.equal(payload.action, 'submit')
  assert.equal(payload.fullName, validBody.fullName)
  assert.equal(payload.presentationDone, 'Yes')
  assert.equal(payload.potentialFollowUp, 'No')
  assert.equal(payload.onTheSpotCloseCase, 'No')
  assert.equal(payload.gmName, '')
  assert.equal(payload.anp, '')
  assert.equal(payload.existingInsurancePlans, 'Medical Card')
  assert.equal('submissionId' in payload, false)
  assert.equal('consent' in payload, false)
})

test('rejects invalid combined fields before any Apps Script write', async () => {
  globalThis.fetch = async () => assert.fail('Invalid survey reached Apps Script')
  for (const overrides of [
    { fullName: '' }, { consent: false }, { presentationDone: '' },
    { potentialFollowUp: 'Maybe' }, { onTheSpotCloseCase: 'Yes', anp: '' },
    { onTheSpotCloseCase: 'Yes', anp: '1.234' }, { icLast4: '12' },
    { agentEmail: 'invalid' },
  ]) {
    const response = await onRequest({ request: post({ ...validSubmission, ...overrides }), env })
    assert.equal(response.status, 400, JSON.stringify(overrides))
  }
})

test('combined submission requires ANP only for Yes and rejects malformed destination IDs', async () => {
  globalThis.fetch = async (_url, options) => {
    const payload = JSON.parse(options.body)
    assert.equal(payload.anp, payload.onTheSpotCloseCase === 'Yes' ? '1500.50' : '')
    return Response.json({ success: true, submissionId })
  }
  for (const overrides of [{ onTheSpotCloseCase: 'Yes', anp: '1500.50' }, { anp: '123' }]) {
    assert.equal((await onRequest({ request: post({ ...validSubmission, ...overrides }), env })).status, 200)
  }
  globalThis.fetch = async () => Response.json({ success: true })
  assert.equal((await onRequest({ request: post(validSubmission), env })).status, 502)
})

function post(body = validBody, headers = {}) {
  return new Request('https://survey.example/api/submit-lead', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', ...headers },
    body: JSON.stringify(body),
  })
}

afterEach(() => {
  globalThis.fetch = originalFetch
})

test('rejects unsupported methods with Allow header', async () => {
  const response = await onRequest({
    request: new Request('https://survey.example/api/submit-lead', { method: 'PUT' }),
    env,
  })
  assert.equal(response.status, 405)
  assert.equal(response.headers.get('Allow'), 'GET, POST')
})

test('health check identifies the Apps Script deployment', async () => {
  globalThis.fetch = async (url) => {
    assert.equal(new URL(url).searchParams.get('route'), 'general')
    return Response.json({
    success: true,
    service: 'GE Survey Lead Submission',
    build: '2026-11-28-current-sheet-names-v3',
    destinationSheet: 'GE General Form',
    })
  }

  const response = await onRequest({
    request: new Request('https://survey.example/api/submit-lead'),
    env,
  })

  assert.equal(response.status, 200)
  assert.deepEqual(await response.json(), {
    success: true,
    destination: {
      service: 'GE Survey Lead Submission',
      build: '2026-11-28-current-sheet-names-v3',
      sheet: 'GE General Form',
    },
  })
})

test('accepts an Apps Script JSON response with a byte-order mark', async () => {
  globalThis.fetch = async () => new Response(
    `\uFEFF${JSON.stringify({ success: true, submissionId })}`,
    { headers: { 'Content-Type': 'application/json' } },
  )

  const response = await onRequest({ request: post(), env })

  assert.equal(response.status, 200)
  assert.deepEqual(await response.json(), { success: true, submissionId })
})

test('creates a lead and returns its submission ID', async () => {
  let forwardedUrl
  let forwardedPayload
  globalThis.fetch = async (url, options) => {
    forwardedUrl = url
    forwardedPayload = JSON.parse(options.body)
    return Response.json({ success: true, submissionId })
  }

  const response = await onRequest({ request: post(), env })
  assert.equal(response.status, 200)
  assert.deepEqual(await response.json(), { success: true, submissionId })
  assert.equal(forwardedUrl, env.GOOGLE_SHEETS_WEBHOOK_URL + '?route=general')
  assert.deepEqual(Object.keys(forwardedPayload), [
    'action',
    'date',
    'roadshowLocation',
    'roadshowState',
    'fullName',
    'mobileNumber',
    'icLast4',
    'agentName',
    'agentId',
    'agentEmail',
    'gmName',
    'currentInsuranceCompany',
    'ageBand',
    'maritalStatus',
    'employmentType',
    'monthlyPersonalIncome',
    'existingInsurancePlans',
    'financialPriorities',
  ])
  assert.equal(forwardedPayload.action, 'create')
  assert.equal(forwardedPayload.agentEmail, 'agent@example.com')
  assert.equal(forwardedPayload.roadshowLocation, 'BP Expo')
  assert.equal('consent' in forwardedPayload, false)
})

test('allows GM Name to be blank', async () => {
  let forwardedPayload
  globalThis.fetch = async (_url, options) => {
    forwardedPayload = JSON.parse(options.body)
    return Response.json({ success: true, submissionId })
  }

  const response = await onRequest({
    request: post({ ...validBody, gmName: '' }),
    env,
  })

  assert.equal(response.status, 200)
  assert.equal(forwardedPayload.gmName, '')
})

test('allows every Your Profile field to be blank', async () => {
  let forwardedPayload
  globalThis.fetch = async (_url, options) => {
    forwardedPayload = JSON.parse(options.body)
    return Response.json({ success: true, submissionId })
  }

  const response = await onRequest({
    request: post({
      ...validBody,
      ageBand: '',
      maritalStatus: '',
      employmentType: '',
      monthlyPersonalIncome: '',
      existingInsurancePlans: [],
      financialPriorities: [],
    }),
    env,
  })
  assert.equal(response.status, 200)
  assert.equal(forwardedPayload.ageBand, '')
  assert.equal(forwardedPayload.existingInsurancePlans, '')
  assert.equal(forwardedPayload.financialPriorities, '')
})

test('forwards only the submission ID and four outcome fields when completing a lead', async () => {
  let forwardedPayload
  globalThis.fetch = async (_url, options) => {
    forwardedPayload = JSON.parse(options.body)
    return Response.json({ success: true })
  }

  const response = await onRequest({ request: post(validCompletion), env })
  assert.equal(response.status, 200)
  assert.deepEqual(Object.keys(forwardedPayload), [
    'action',
    'submissionId',
    'presentationDone',
    'potentialFollowUp',
    'onTheSpotCloseCase',
    'anp',
  ])
  assert.deepEqual(forwardedPayload, validCompletion)
})

test('rejects invalid popup answers and ANP values', async () => {
  const invalidAnswer = await onRequest({
    request: post({ ...validCompletion, presentationDone: 'Maybe' }),
    env,
  })
  assert.equal(invalidAnswer.status, 400)

  const invalidAnp = await onRequest({
    request: post({ ...validCompletion, onTheSpotCloseCase: 'Yes', anp: 'RM 1,200' }),
    env,
  })
  const result = await invalidAnp.json()
  assert.equal(invalidAnp.status, 400)
  assert.equal(result.error, 'ANP must be a number with no more than two decimal places')
})

test('requires ANP only for an on-the-spot close', async () => {
  const missingForYes = await onRequest({
    request: post({ ...validCompletion, onTheSpotCloseCase: 'Yes', anp: '' }),
    env,
  })
  assert.equal(missingForYes.status, 400)

  let forwardedPayload
  globalThis.fetch = async (_url, options) => {
    forwardedPayload = JSON.parse(options.body)
    return Response.json({ success: true })
  }
  const noClose = await onRequest({ request: post(validCompletion), env })
  assert.equal(noClose.status, 200)
  assert.equal(forwardedPayload.anp, '')
})

test('rejects requests that are not JSON', async () => {
  const request = new Request('https://survey.example/api/submit-lead', {
    method: 'POST',
    headers: { 'Content-Type': 'text/plain' },
    body: '{}',
  })
  const response = await onRequest({ request, env })
  assert.equal(response.status, 415)
})

test('rejects a roadshow state outside West Malaysia', async () => {
  const response = await onRequest({
    request: post({ ...validBody, roadshowState: 'Sabah' }),
    env,
  })
  assert.equal(response.status, 400)
})

test('accepts Food Bayana as a roadshow location', async () => {
  let forwardedPayload
  globalThis.fetch = async (_url, options) => {
    forwardedPayload = JSON.parse(options.body)
    return Response.json({ success: true, submissionId })
  }

  const response = await onRequest({
    request: post({ ...validBody, roadshowLocation: 'Food Bayana' }),
    env,
  })
  assert.equal(response.status, 200)
  assert.equal(forwardedPayload.roadshowLocation, 'Food Bayana')
})

for (const roadshowLocation of ROADSHOW_LOCATIONS) {
  test(`accepts ${roadshowLocation} as a roadshow location`, async () => {
    let forwardedPayload
    globalThis.fetch = async (_url, options) => {
      forwardedPayload = JSON.parse(options.body)
      return Response.json({ success: true, submissionId })
    }

    const response = await onRequest({
      request: post({ ...validBody, roadshowLocation }),
      env,
    })

    assert.equal(response.status, 200)
    assert.equal(forwardedPayload.roadshowLocation, roadshowLocation)
  })
}

test('rejects an oversized roadshow location', async () => {
  const response = await onRequest({
    request: post({ ...validBody, roadshowLocation: 'x'.repeat(151) }),
    env,
  })
  assert.equal(response.status, 400)
  assert.match((await response.json()).error, /roadshowLocation/)
})

test('rejects an invalid agent email address', async () => {
  const response = await onRequest({
    request: post({ ...validBody, agentEmail: 'not-an-email' }),
    env,
  })
  assert.equal(response.status, 400)
})

test('returns the Apps Script diagnostic when the destination reports an error', async () => {
  globalThis.fetch = async () => Response.json({
    success: false,
    error: 'Sheet header mismatch. Column 6 does not match',
  })

  const response = await onRequest({ request: post(), env })
  const result = await response.json()
  assert.equal(response.status, 502)
  assert.equal(result.error, 'Data destination reported an error')
  assert.equal(result.details, 'Sheet header mismatch. Column 6 does not match')
})

test('reports a nested destination error without accepting the other API schema', async () => {
  globalThis.fetch = async () => Response.json({
    ok: false,
    api: 'tracking',
    error: { code: 'UNKNOWN_ACTION', message: 'Unsupported action: create' },
  })
  const response = await onRequest({ request: post(), env })
  assert.equal(response.status, 502)
  assert.equal((await response.json()).details, 'Unsupported action: create')
})

test('health check identifies an unexpected API without exposing its response data', async () => {
  globalThis.fetch = async () => Response.json({
    ok: false,
    api: 'tracking',
    error: { code: 'UNKNOWN_ACTION', privateData: 'do not expose this' },
  })
  const response = await onRequest({
    request: new Request('https://survey.example/api/submit-lead'), env,
  })
  const result = await response.json()
  assert.equal(response.status, 502)
  assert.match(result.details, /api: tracking; ok: false/)
  assert.doesNotMatch(JSON.stringify(result), /do not expose this/)
})
