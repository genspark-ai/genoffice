import type { TriState } from './format-cells'

/// Office's check box for a setting the selection may hold both ways: '' shows
/// as mixed and leaves the cells as they are. Mixed comes back into the cycle
/// only where the dialog opened on it.
export function TriStateCheck({
  label,
  value,
  initial,
  onChange,
}: {
  readonly label: string
  readonly value: TriState
  /// the state the dialog opened with
  readonly initial: TriState
  readonly onChange: (value: TriState) => void
}): React.JSX.Element {
  const next: TriState = value === 'on' ? 'off' : value === 'off' && initial === '' ? '' : 'on'
  return (
    <label className="dlg-check">
      <input
        type="checkbox"
        checked={value === 'on'}
        ref={(el) => {
          if (el) el.indeterminate = value === ''
        }}
        onChange={() => onChange(next)}
      />
      {label}
    </label>
  )
}
