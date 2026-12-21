import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { test } from 'node:test'
import vm from 'node:vm'
import { transformWithOxc } from 'vite'

// Exercise the actual component handlers without a browser or extra packages.
// Native HTML required/pattern validation is still a browser responsibility.
const source = readFileSync(new URL('../src/App.jsx', import.meta.url), 'utf8')
  .replace(/^import .*\r?\n/gm, '')
  .replace('export default function App()', 'function App()')
const transformed = await transformWithOxc(source, 'App.jsx', {
  jsx: { runtime: 'classic', pragma: 'jsx', pragmaFrag: 'Fragment' },
})

function setup(fetcher = async () => Response.json({ success: true, submissionId: 'saved-id' })) {
  const slots = []
  const requests = []
  let cursor = 0
  const context = vm.createContext({
    jsx: (type, props, ...children) => {
      const allProps = { ...props, children }
      return typeof type === 'function' ? type(allProps) : { type, props: allProps }
    },
    Fragment: 'fragment',
    useState(initial) {
      const index = cursor++
      if (!(index in slots)) slots[index] = initial
      return [slots[index], (value) => { slots[index] = typeof value === 'function' ? value(slots[index]) : value }]
    },
    useRef(initial) {
      const index = cursor++
      if (!(index in slots)) slots[index] = { current: initial }
      return slots[index]
    },
    useEffect() {},
    useRoadshowLocations: () => ({ locations: ['BP Expo'], locationsLoading: false, locationError: '', retryLocations() {} }),
    AbortController,
    window: { setTimeout, clearTimeout, scrollTo() {} },
    fetch: (url, options) => {
      requests.push({ url, body: JSON.parse(options.body) })
      return fetcher(url, options)
    },
  })
  vm.runInContext(transformed.code + '\nglobalThis.App = App;', context)
  let tree
  const render = () => { cursor = 0; tree = context.App(); return tree }
  render()
  const find = (predicate) => {
    const matches = []
    function visit(node) {
      if (Array.isArray(node)) { node.forEach(visit); return }
      if (!node || typeof node !== 'object') return
      if (predicate(node)) matches.push(node)
      visit(node.props?.children)
    }
    visit(tree)
    return matches
  }
  const set = (name, value) => {
    const field = find((node) => node.props?.name === name && ['input', 'select'].includes(node.type))[0]
    assert.ok(field, `Missing field: ${name}`)
    field.props.onChange({ target: { name, value, type: field.props.type, checked: value === true } })
    render()
  }
  const continueForm = () => find((node) => node.type === 'form' && node.props.role !== 'dialog')[0]
  const dialog = () => find((node) => node.props?.role === 'dialog')[0]
  const event = () => ({ preventDefault() {} })
  const fillMain = () => {
    for (const [name, value] of Object.entries({
      fullName: 'Test Person', mobileNumber: '01112345678', icLast4: '0123',
      date: '2026-12-21', roadshowLocation: 'BP Expo', roadshowState: 'Selangor',
      agentName: 'Test Agent', agentId: '0012048', agentEmail: 'agent@example.test', consent: true,
    })) set(name, value)
  }
  const openPopup = () => { continueForm().props.onSubmit(event()); render() }
  const fillPopup = () => {
    set('presentationDone', 'Yes'); set('potentialFollowUp', 'No'); set('onTheSpotCloseCase', 'No')
  }
  return { requests, render, find, set, fillMain, openPopup, fillPopup, dialog, event }
}

test('Continue opens the popup locally; final confirmation sends all answers once', async () => {
  const app = setup()
  app.fillMain()
  app.openPopup()
  assert.ok(app.dialog())
  assert.equal(app.requests.length, 0)
  app.fillPopup()
  await app.dialog().props.onSubmit(app.event())
  app.render()
  assert.equal(app.requests.length, 1)
  const { url, body } = app.requests[0]
  assert.equal(url, '/api/submit-lead')
  assert.equal(body.action, 'submit')
  assert.equal(body.fullName, 'Test Person')
  assert.equal(body.presentationDone, 'Yes')
  assert.equal(body.consent, true)
  assert.equal(body.gmName, '')
  assert.equal('submissionId' in body, false)
  assert.equal('employmentTypeOther' in body, false)
  assert.equal(app.dialog(), undefined)
  assert.equal(app.find((node) => node.props?.name === 'fullName')[0].props.value, '')
})

test('a failed final save preserves main and popup answers for retry', async () => {
  const app = setup(async () => Response.json({ success: false, error: 'Destination unavailable' }, { status: 502 }))
  app.fillMain(); app.openPopup(); app.fillPopup()
  await app.dialog().props.onSubmit(app.event())
  app.render()
  assert.ok(app.dialog())
  assert.equal(app.find((node) => node.props?.name === 'fullName')[0].props.value, 'Test Person')
  assert.equal(app.find((node) => node.props?.name === 'presentationDone' && node.props.value === 'Yes')[0].props.checked, true)
  assert.ok(app.find((node) => node.props?.role === 'alert').length)
  assert.equal(app.find((node) => node.type === 'button' && node.props.type === 'submit').every((node) => !node.props.disabled), true)
})

test('double-clicks cannot issue parallel saves; confirm is disabled while waiting', async () => {
  let finish
  const app = setup(() => new Promise((resolve) => { finish = resolve }))
  app.fillMain(); app.openPopup(); app.fillPopup()
  const submit = app.dialog().props.onSubmit
  const first = submit(app.event())
  await submit(app.event())
  app.render()
  assert.equal(app.requests.length, 1)
  assert.equal(app.find((node) => node.type === 'button' && node.props.type === 'submit').every((node) => node.props.disabled), true)
  finish(Response.json({ success: true, submissionId: 'saved-id' }))
  await first
  app.render()
  assert.equal(app.dialog(), undefined)
})

test('Back preserves both sections and does not save a draft', () => {
  const app = setup()
  app.fillMain(); app.openPopup(); app.fillPopup()
  app.find((node) => node.type === 'button' && node.props.className === 'secondary-button')[0].props.onClick()
  app.render()
  assert.equal(app.dialog(), undefined)
  assert.equal(app.requests.length, 0)
  assert.equal(app.find((node) => node.props?.name === 'fullName')[0].props.value, 'Test Person')
  app.openPopup()
  assert.equal(app.find((node) => node.props?.name === 'presentationDone' && node.props.value === 'Yes')[0].props.checked, true)
})

test('timeout preserves answers, warns of an uncertain save and does not retry automatically', async () => {
  const app = setup(async () => { const error = new Error('Aborted'); error.name = 'AbortError'; throw error })
  app.fillMain(); app.openPopup(); app.fillPopup()
  await app.dialog().props.onSubmit(app.event())
  app.render()
  assert.equal(app.requests.length, 1)
  assert.ok(app.dialog())
  const alert = app.find((node) => node.props?.role === 'alert')[0]
  assert.match(JSON.stringify(alert.props.children), /may have reached Google Sheets/)
})

test('Others and conditional ANP are validated locally before any save', async () => {
  const app = setup()
  app.fillMain()
  app.set('employmentType', 'Others')
  app.openPopup()
  assert.equal(app.dialog(), undefined)
  assert.equal(app.requests.length, 0)
  app.set('employmentTypeOther', 'Contractor')
  app.openPopup(); app.fillPopup()
  app.set('onTheSpotCloseCase', 'Yes')
  await app.dialog().props.onSubmit(app.event())
  app.render()
  assert.equal(app.requests.length, 0)
  app.set('anp', '1200.25')
  await app.dialog().props.onSubmit(app.event())
  assert.equal(app.requests[0].body.employmentType, 'Others: Contractor')
  assert.equal(app.requests[0].body.anp, '1200.25')
})
