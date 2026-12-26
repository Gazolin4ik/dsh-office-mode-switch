// Static harness for the client bundle: loads it the way the browser module
// loader does, then registers it on a fake context and renders the component.
import fs from 'node:fs'
import path from 'node:path'

const loaded = []
const window = {
  __ModuleLoader__: {
    load({ id, factory }) {
      loaded.push({ id, factory })
    },
  },
  addEventListener() {},
  removeEventListener() {},
  dispatchEvent() {},
}
globalThis.window = window
globalThis.CustomEvent = class CustomEvent {
  constructor(type, init) {
    this.type = type
    this.detail = init && init.detail
  }
}

const React = {
  createElement: (type, props, ...children) => ({ type, props: props || {}, children }),
  useState: initial => [initial, () => {}],
  useEffect: () => {},
}

const file = path.resolve(process.argv[2])
const source = fs.readFileSync(file, 'utf8')
new Function('window', source)(window)
void globalThis

if (loaded.length !== 1) throw new Error('expected one module registration, got ' + loaded.length)
const { id, factory } = loaded[0]
if (id !== '@local/office-mode-switch') throw new Error('unexpected module id: ' + id)

const api = factory(name => {
  if (name === 'react') return React
  throw new Error('unexpected require: ' + name)
})

if (typeof api.apply !== 'function') throw new Error('apply is missing')
if (!Array.isArray(api.inject)) throw new Error('inject is missing')

const registrations = []
const ctx = {
  get: () => ({ rpc: { call: async () => ({ ok: true, value: { mode: null } }) } }),
  slots: {
    inject(owner, install) {
      install()
    },
    register(options, component) {
      registrations.push({ options, component })
      return () => {}
    },
  },
}
api.apply(ctx)

if (registrations.length !== 1) throw new Error('expected one slot registration, got ' + registrations.length)
const { options, component } = registrations[0]
// The buttons must live above the input card, never inside the text row.
if (options.name !== 'conversation.input.dock') throw new Error('wrong slot: ' + options.name)
if (typeof component !== 'function') throw new Error('component is not a function')

const extra = options.inject ? options.inject() : {}
if (!extra.connection) throw new Error('connection was not injected')

const blank = component({ ...extra, session: { blank: true }, sessionId: 's1' })
if (blank !== null) throw new Error('component must hide on a blank session')

const active = component({ ...extra, session: { blank: false }, sessionId: 's1' })
if (!active || active.type !== 'div') throw new Error('component must render on an active session')
if (active.props.className !== 'oms-dock') throw new Error('dock root class changed: ' + active.props.className)

const walk = (node, visit) => {
  if (Array.isArray(node)) return node.forEach(child => walk(child, visit))
  if (!node || typeof node !== 'object') return
  visit(node)
  if (Array.isArray(node.children)) node.children.forEach(child => walk(child, visit))
}
const collect = (root, type) => {
  const found = []
  walk(root, node => { if (node.type === type) found.push(node) })
  return found
}

const buttons = collect(active, 'button')
if (buttons.length !== 2) throw new Error('expected two buttons, got ' + buttons.length)
const labels = buttons.map(button => button.children.filter(child => typeof child === 'string').join(''))
if (labels.join(',') !== 'Word,Excel') throw new Error('unexpected labels: ' + labels.join(','))
for (const button of buttons) {
  if (button.props.className !== 'oms-mode-action') throw new Error('button class changed: ' + button.props.className)
  const icon = collect(button, 'svg')[0]
  if (!icon) throw new Error('button lost its icon: ' + labels.join(','))
  if (icon.props.width !== 18 || icon.props.height !== 18) throw new Error('icon size changed')
}
const groups = collect(active, 'div').filter(node => node.props.role === 'group')
if (groups.length !== 1) throw new Error('expected one labelled group, got ' + groups.length)

const noSession = component({ ...extra, session: { blank: false } })
if (noSession !== null) throw new Error('component must hide without a session id')

console.log('ok: dock registration, blank/active gating, icon buttons verified')
