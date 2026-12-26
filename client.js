window.__ModuleLoader__.load({
  id: '@local/office-mode-switch',
  factory(require) {
    const React = require('react')
    const h = React.createElement
    const MODES = [['word', 'Word'], ['excel', 'Excel']]
    const EVENT = 'dsh-office-mode-change'
    const STYLE_ATTR = 'data-office-mode-switch'

    /* The same icon lines the host's own Word/Excel buttons use. */
    const ICONS = {
      word: 'M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8zM14 2v6h6M8 13h8M8 17h6',
      excel:
        'M4 3h16a1 1 0 0 1 1 1v16a1 1 0 0 1-1 1H4a1 1 0 0 1-1-1V4a1 1 0 0 1 1-1ZM3 9h18M3 15h18M9 3v18M15 3v18',
    }

    /*
     * The host keeps its Word/Excel buttons on the row above the composer and
     * only while the session is blank (conversation.hero.modeActions). This row
     * puts the same two buttons in the same place for every session — inside
     * conversation.input.dock, which sits above the input card, so the buttons
     * never take room from the text field.
     *
     * Geometry and type copy the host's hero row: the row is the card's
     * max-width plus its side clearance, right-padded by 20px, and every button
     * is a 28px quiet chip with an 18px icon.
     */
    const CSS = `
.oms-dock {
  box-sizing: border-box;
  display: flex;
  align-items: center;
  justify-content: flex-end;
  gap: 8px;
  width: 100%;
  max-width: min(100%, calc(var(--dsh-composer-card-max-width, 100%) + 2 * var(--dsh-composer-side-clearance, 16px)));
  margin: 0 auto;
  padding: 0 20px;
}
.oms-cluster {
  display: flex;
  align-items: center;
  gap: 2px;
  width: max-content;
  max-width: 100%;
}
.oms-mode-action {
  box-sizing: border-box;
  display: inline-flex;
  align-items: center;
  gap: 6px;
  height: 28px;
  padding: 0 8px;
  border: 0;
  border-radius: 8px;
  background: transparent;
  color: var(--dsw-alias-label-primary, #1f1e1d);
  font: inherit;
  font-size: 13px;
  font-weight: 500;
  line-height: 20px;
  white-space: nowrap;
  cursor: pointer;
  transition: background-color .12s ease, color .12s ease, transform .12s ease;
}
.oms-mode-action:hover:not(:disabled) {
  background: var(--dsw-alias-interactive-bg-hover, rgba(127, 127, 127, .14));
}
.oms-mode-action[aria-pressed="true"] {
  background: color-mix(in srgb, var(--dsw-alias-state-business-primary, #2f6feb) 10%, transparent);
  color: var(--dsw-alias-state-business-primary, #2f6feb);
}
.oms-mode-action:active:not(:disabled) { transform: scale(.98); }
.oms-mode-action:focus-visible {
  outline: 2px solid var(--dsw-alias-state-business-primary, #2f6feb);
  outline-offset: 2px;
}
.oms-mode-action:disabled { opacity: .55; cursor: default; }
.oms-error {
  max-width: 220px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-size: 11px;
  line-height: 16px;
  color: var(--dsw-alias-state-error-primary, #b42318);
}
`.trim()

    function ensureStyles() {
      if (typeof document === 'undefined') return
      const head = document.head || document.documentElement
      if (!head) return
      if (head.querySelector('style[' + STYLE_ATTR + ']') !== null) return
      const style = document.createElement('style')
      style.setAttribute(STYLE_ATTR, 'styles')
      style.textContent = CSS
      head.appendChild(style)
    }

    function OfficeModeSwitch(props) {
      const connection = props.connection
      const sessionId = props.sessionId
      const session = props.session
      const ready = Boolean(connection && sessionId)
      const [mode, setMode] = React.useState(null)
      const [busy, setBusy] = React.useState(false)
      const [error, setError] = React.useState('')

      React.useEffect(() => {
        ensureStyles()
      }, [])

      React.useEffect(() => {
        if (!ready) return undefined
        let cancelled = false
        const controller = new AbortController()
        try {
          connection.rpc
            .call('/api', 'office-templates', { endpoint: 'state', sessionId }, controller.signal)
            .then(result => {
              if (cancelled || !result || !result.ok) return
              const value = result.value || {}
              setMode(value.mode || null)
            })
            .catch(() => {})
        } catch (failure) {
          /* the composer stays usable when the Office service is absent */
        }
        const onEvent = event => {
          const detail = event && event.detail ? event.detail : {}
          if (detail.sessionId === sessionId && !cancelled) setBusy(false)
        }
        window.addEventListener(EVENT, onEvent)
        return () => {
          cancelled = true
          controller.abort()
          window.removeEventListener(EVENT, onEvent)
        }
      }, [ready, sessionId])

      const blank = !session || session.blank === true
      if (!ready || blank) return null

      const timeout = () => (typeof AbortSignal !== 'undefined' && AbortSignal.timeout
        ? AbortSignal.timeout(10000)
        : undefined)

      const pick = async next => {
        if (busy) return
        setBusy(true)
        setError('')
        try {
          const result = await connection.rpc.call(
            '/api',
            'office-templates',
            { endpoint: 'mode', sessionId, mode: next },
            timeout(),
          )
          if (!result || !result.ok) {
            const message = result && result.error && result.error.message
            throw new Error(message || 'Office request failed')
          }
          const value = result.value || {}
          setMode(value.mode || null)
          try {
            window.dispatchEvent(new CustomEvent(EVENT, {
              detail: { sessionId, mode: value.mode || null, origin: 'office-mode-switch' },
            }))
          } catch (dispatchFailure) {
            /* the event only keeps the built-in Office chip in sync */
          }
        } catch (failure) {
          setError(failure && failure.message ? failure.message : String(failure))
        } finally {
          setBusy(false)
        }
      }

      return h(
        'div',
        { className: 'oms-dock' },
        error
          ? h(
              'span',
              { className: 'oms-error', role: 'alert', title: error },
              'не удалось переключить формат',
            )
          : null,
        h(
          'div',
          { className: 'oms-cluster', role: 'group', 'aria-label': 'Формат вывода Office' },
          MODES.map(([id, label]) =>
            h(
              'button',
              {
                key: id,
                type: 'button',
                className: 'oms-mode-action',
                'aria-pressed': mode === id,
                'data-office-mode': id,
                disabled: busy,
                title: mode === id ? 'Вернуться к обычному диалогу' : 'Переключить вывод на ' + label,
                onClick: () => { void pick(mode === id ? null : id) },
              },
              h(
                'svg',
                {
                  width: 18,
                  height: 18,
                  viewBox: '0 0 24 24',
                  fill: 'none',
                  stroke: 'currentColor',
                  strokeWidth: 1.75,
                  strokeLinecap: 'round',
                  strokeLinejoin: 'round',
                  'aria-hidden': true,
                },
                h('path', { d: ICONS[id] }),
              ),
              label,
            ),
          ),
        ),
      )
    }

    function apply(ctx) {
      const connection = ctx.get('connection')
      ensureStyles()
      ctx.slots.inject('conversation.input.dock', () =>
        ctx.slots.register(
          {
            name: 'conversation.input.dock',
            id: 'office-mode-switch',
            order: 30,
            inject: () => ({ connection }),
          },
          OfficeModeSwitch,
        ),
      )
    }

    return { inject: ['slots', 'connection'], apply }
  },
})
