import type { ReactNode } from 'react'
import { Icon, type IconName } from '../icons'

type StyleField = 'fontFamily' | 'fontSize' | 'strokeWidth' | 'edgeStyle' | 'endArrow'

export interface DrawioToolbarState {
  enabled: string[]
  selected: number
  edges: boolean
  vertices: boolean
  hand: boolean
  shapes: boolean
  inspector: boolean
  zoom: number
  flags: number
  styles: Partial<Record<StyleField | 'fillColor' | 'strokeColor' | 'fontColor', string>>
}

interface Props {
  language: string
  state?: DrawioToolbarState
  action(name: string): void
  changeStyle(field: StyleField, value: string): void
  changeZoom(value: number): void
}

export function DrawioToolbar({ language, state, action, changeStyle, changeZoom }: Props) {
  const t = (en: string, zh: string) => (language.startsWith('zh') ? zh : en)
  const button = (
    name: string,
    label: string,
    content: ReactNode,
    pressed?: boolean,
    disabled = false,
  ) => (
    <button
      type="button"
      title={label}
      aria-label={label}
      aria-pressed={pressed}
      disabled={disabled || !state?.enabled.includes(name)}
      onMouseDown={(event) => event.preventDefault()}
      onClick={() => action(name)}
    >
      {content}
    </button>
  )
  const icon = (name: string, label: string, iconName: IconName, pressed?: boolean) =>
    button(name, label, <Icon name={iconName} size={16} />, pressed)
  const select = (
    field: StyleField,
    label: string,
    options: Array<[string, string]>,
    disabled: boolean,
  ) => {
    const value = state?.styles[field] ?? ''
    return (
      <select
        className={`go-draw-${field}`}
        aria-label={label}
        title={label}
        disabled={disabled}
        value={value}
        onChange={(event) => changeStyle(field, event.target.value)}
      >
        <option value="" disabled>
          {label}
        </option>
        {value && !options.some(([option]) => option === value) && (
          <option value={value}>{value}</option>
        )}
        {options.map(([option, text]) => (
          <option key={option} value={option}>
            {text}
          </option>
        ))}
      </select>
    )
  }
  const colors = ['fontColor', 'fillColor', 'strokeColor'] as const
  const swatches = ['A', '▧', '▱']
  const names = [
    t('Text color', '文字颜色'),
    t('Fill color', '填充颜色'),
    t('Stroke color', '线条颜色'),
  ]
  const zoom = state?.zoom ?? 100
  const zoomLevels = [...new Set([25, 50, 75, 100, 125, 150, 200, 300, zoom])].sort((a, b) => a - b)
  const empty = !state?.selected
  return (
    <div
      className="go-draw-tools"
      role="group"
      aria-label={t('Diagram editing toolbar', '绘图编辑工具栏')}
    >
      <div className="go-draw-tool-scroll">
        <div className="go-draw-tool-group">
          {icon('toggleShapes', t('Shape library', '图形库'), 'sidebar', state?.shapes)}
          {icon('undo', t('Undo', '撤销'), 'undo')}
          {icon('redo', t('Redo', '重做'), 'redo')}
        </div>
        <div className="go-draw-tool-group">
          {icon(
            'selectTool',
            t('Select tool', '选择工具'),
            'cursor',
            state ? !state.hand : undefined,
          )}
          {icon('handTool', t('Hand tool', '平移工具'), 'hand', state?.hand)}
          {icon('insertRectangle', t('Insert rectangle', '插入矩形'), 'rectangle')}
          {icon('insertEllipse', t('Insert ellipse', '插入椭圆'), 'ellipse')}
          {icon('insertText', t('Insert text', '插入文字'), 'text')}
        </div>
        <div className="go-draw-tool-group">
          {select(
            'fontFamily',
            t('Font', '字体'),
            ['Helvetica', 'Arial', 'PingFang SC', 'Microsoft YaHei', 'Georgia', 'Courier New'].map(
              (value) => [value, value],
            ),
            empty,
          )}
          {select(
            'fontSize',
            t('Size', '字号'),
            [10, 11, 12, 14, 16, 18, 20, 24, 32, 48].map((value) => [String(value), String(value)]),
            empty,
          )}
          {button('bold', t('Bold', '粗体'), <b>B</b>, Boolean((state?.flags ?? 0) & 1), empty)}
          {button('italic', t('Italic', '斜体'), <i>I</i>, Boolean((state?.flags ?? 0) & 2), empty)}
          {button(
            'underline',
            t('Underline', '下划线'),
            <u>U</u>,
            Boolean((state?.flags ?? 0) & 4),
            empty,
          )}
          {colors.map((key, index) => {
            const color = state?.styles[key]
            return (
              <span className="go-draw-tool-color" key={key}>
                {button(
                  key,
                  names[index],
                  <>
                    <span>{swatches[index]}</span>
                    <span
                      aria-hidden="true"
                      style={{ backgroundColor: color === 'none' ? 'transparent' : color }}
                    />
                  </>,
                  undefined,
                  empty || (key === 'fillColor' && !state?.vertices),
                )}
              </span>
            )
          })}
        </div>
        <div className="go-draw-tool-group">
          {select(
            'strokeWidth',
            t('Weight', '线宽'),
            [1, 2, 3, 4, 6, 8].map((value) => [String(value), `${value} px`]),
            empty,
          )}
          {select(
            'edgeStyle',
            t('Routing', '走线'),
            [
              ['none', t('Straight', '直线')],
              ['orthogonalEdgeStyle', t('Orthogonal', '直角')],
              ['elbowEdgeStyle', t('Elbow', '折线')],
            ],
            !state?.edges,
          )}
          {select(
            'endArrow',
            t('Arrowhead', '箭头'),
            [
              ['none', t('None', '无箭头')],
              ['classic', t('Classic', '实心箭头')],
              ['open', t('Open', '开放箭头')],
              ['block', t('Block', '三角箭头')],
            ],
            !state?.edges,
          )}
          {icon('alignCellsLeft', t('Align left', '左对齐'), 'align')}
        </div>
      </div>
      <div className="go-draw-tool-group go-draw-tool-view">
        <select
          aria-label={t('Zoom', '缩放')}
          value={zoom}
          onChange={(event) => changeZoom(Number(event.target.value))}
          disabled={!state}
        >
          {zoomLevels.map((level) => (
            <option key={level} value={level}>
              {level}%
            </option>
          ))}
        </select>
        {icon('fitWindow', t('Fit diagram', '适应图形'), 'fit')}
        {icon('format', t('Properties', '属性面板'), 'inspector', state?.inspector)}
      </div>
    </div>
  )
}
