import { useState } from 'react'

export function HelpTip({ text }: { text: string }) {
  const [open, setOpen] = useState(false)
  return (
    <span
      className="help-tip"
      onMouseEnter={() => setOpen(true)}
      onMouseLeave={() => setOpen(false)}
    >
      <button
        type="button"
        className="help-btn"
        aria-label="Подсказка"
        onClick={(e) => {
          e.preventDefault()
          e.stopPropagation()
          setOpen((v) => !v)
        }}
      >
        ?
      </button>
      {open && <span className="help-pop">{text}</span>}
    </span>
  )
}
