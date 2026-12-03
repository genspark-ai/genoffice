import type { CommandId } from './commands'

/**
 * The Slides menu bar as data: which command sits where, in PowerPoint for
 * Mac's order. The main process turns it into the native menu.
 */

/** items the host builds itself: shell-dependent or platform-only entries */
export type MenuSlot =
  | 'new-presentation'
  | 'open-recent'
  | 'open-new-window'
  | 'extra-file-items'
  | 'close'
  | 'settings'
  | 'dev-tools'
  | 'window-items'

export type MenuNode<K extends string = string> =
  | CommandId
  | '---'
  /** a command shown under a label other than its own, with the pick it stands for */
  | { readonly cmd: CommandId; readonly label: K; readonly payload?: string }
  | { readonly submenu: K; readonly items: readonly MenuNode<K>[] }
  | { readonly role: 'selectAll'; readonly label: K }
  | { readonly slot: MenuSlot }

export interface MenuTop<K extends string = string> {
  readonly label: K
  /** the menu macOS adds its window list to */
  readonly role?: 'window'
  readonly items: readonly MenuNode<K>[]
}

export const MENU_LAYOUT = [
  {
    label: 'menuFile',
    items: [
      { slot: 'new-presentation' },
      'new-from-template',
      'open',
      { slot: 'open-recent' },
      { slot: 'open-new-window' },
      { slot: 'extra-file-items' },
      '---',
      { slot: 'close' },
      'save',
      'save-as',
      'save-as-template',
      'name-with-ai',
      {
        submenu: 'menuExport',
        items: ['export-pdf', 'export-images', 'export-images-jpg', 'export-video'],
      },
      'file-move',
      'file-rename',
      '---',
      'always-read-only',
      '---',
      'page-setup',
      'print',
      '---',
      'properties',
      { slot: 'settings' },
    ],
  },
  {
    label: 'menuEdit',
    items: [
      'undo',
      'redo',
      '---',
      'cut',
      'copy',
      '---',
      'paste',
      'paste-special',
      'paste-match-formatting',
      '---',
      'clear',
      { role: 'selectAll', label: 'menuSelectAll' },
      'duplicate',
      'delete-slide',
      '---',
      'remove-section',
      'rename-section',
      '---',
      { submenu: 'menuFindMenu', items: ['find', 'replace', 'replace-fonts'] },
    ],
  },
  {
    label: 'menuView',
    items: [
      'view-normal',
      'view-sorter',
      'view-notes',
      'view-outline',
      'view-reading',
      { cmd: 'presenter-view', label: 'menuPresenterView' },
      { cmd: 'play-from-start', label: 'menuSlideShow' },
      '---',
      { submenu: 'menuMaster', items: ['slide-master', 'handout-master', 'notes-master'] },
      '---',
      'header-footer',
      '---',
      'toggle-ruler',
      {
        submenu: 'menuGridAndGuides',
        items: [
          'toggle-smart-guides',
          'toggle-guides',
          'toggle-gridlines',
          '---',
          'toggle-snap-to-grid',
          '---',
          'grid-options',
        ],
      },
      {
        submenu: 'menuZoom',
        items: ['zoom-fit', 'zoom-in', 'zoom-out', 'zoom-reset', '---', 'zoom-dialog'],
      },
      { slot: 'dev-tools' },
    ],
  },
  {
    label: 'menuInsert',
    items: [
      'new-slide',
      'duplicate-slide',
      { submenu: 'menuSlidesFrom', items: ['reuse-slides', 'import-outline'] },
      '---',
      'add-section',
      'new-comment',
      '---',
      'insert-text-box',
      'insert-wordart',
      'header-footer',
      'insert-date-time',
      'insert-slide-number',
      '---',
      'insert-table',
      {
        submenu: 'menuChart',
        items: [
          { cmd: 'insert-chart', label: 'menuChartColumn', payload: 'bar' },
          { cmd: 'insert-chart', label: 'menuChartBar', payload: 'barH' },
          { cmd: 'insert-chart', label: 'menuChartLine', payload: 'lineNoMarkers' },
          { cmd: 'insert-chart', label: 'menuChartArea', payload: 'area' },
          { cmd: 'insert-chart', label: 'menuChartPie', payload: 'pie' },
          { cmd: 'insert-chart', label: 'menuChartTreemap', payload: 'treemap' },
          { cmd: 'insert-chart', label: 'menuChartSunburst', payload: 'sunburst' },
          { cmd: 'insert-chart', label: 'menuChartHistogram', payload: 'histogram' },
          { cmd: 'insert-chart', label: 'menuChartPareto', payload: 'pareto' },
          { cmd: 'insert-chart', label: 'menuChartBoxWhisker', payload: 'boxWhisker' },
          { cmd: 'insert-chart', label: 'menuChartScatter', payload: 'scatterMarkers' },
          { cmd: 'insert-chart', label: 'menuChartWaterfall', payload: 'waterfall' },
          { cmd: 'insert-chart', label: 'menuChartFunnel', payload: 'funnel' },
          { cmd: 'insert-chart', label: 'menuChartStock', payload: 'stockHLC' },
          { cmd: 'insert-chart', label: 'menuChartSurface', payload: 'surface3D' },
          { cmd: 'insert-chart', label: 'menuChartRadar', payload: 'radar' },
        ],
      },
      {
        submenu: 'menuSmartArt',
        items: [
          { cmd: 'insert-smartart', label: 'menuSmartArtList', payload: 'list' },
          {
            cmd: 'insert-smartart',
            label: 'menuSmartArtHorizontalBulletList',
            payload: 'horizontalBulletList',
          },
          {
            cmd: 'insert-smartart',
            label: 'menuSmartArtBendingPictureAccentList',
            payload: 'bendingPictureAccentList',
          },
          {
            cmd: 'insert-smartart',
            label: 'menuSmartArtContinuousPictureList',
            payload: 'continuousPictureList',
          },
          {
            cmd: 'insert-smartart',
            label: 'menuSmartArtVerticalPictureAccentList',
            payload: 'verticalPictureAccentList',
          },
          {
            cmd: 'insert-smartart',
            label: 'menuSmartArtVerticalBlockList',
            payload: 'verticalBlockList',
          },
          {
            cmd: 'insert-smartart',
            label: 'menuSmartArtVerticalChevronList',
            payload: 'verticalChevronList',
          },
          { cmd: 'insert-smartart', label: 'menuSmartArtPyramidList', payload: 'pyramidList' },
          { cmd: 'insert-smartart', label: 'menuSmartArtTargetList', payload: 'targetList' },
          {
            cmd: 'insert-smartart',
            label: 'menuSmartArtHierarchyList',
            payload: 'hierarchyList',
          },
          { cmd: 'insert-smartart', label: 'menuSmartArtProcess', payload: 'process' },
          {
            cmd: 'insert-smartart',
            label: 'menuSmartArtContinuousBlockProcess',
            payload: 'continuousBlockProcess',
          },
          {
            cmd: 'insert-smartart',
            label: 'menuSmartArtBasicTimeline',
            payload: 'basicTimeline',
          },
          { cmd: 'insert-smartart', label: 'menuSmartArtChevronList', payload: 'chevronList' },
          { cmd: 'insert-smartart', label: 'menuSmartArtCycle', payload: 'cycle' },
          { cmd: 'insert-smartart', label: 'menuSmartArtHierarchy', payload: 'hierarchy' },
          { cmd: 'insert-smartart', label: 'menuSmartArtRadialList', payload: 'radialList' },
          { cmd: 'insert-smartart', label: 'menuSmartArtBasicTarget', payload: 'basicTarget' },
          { cmd: 'insert-smartart', label: 'menuSmartArtVenn', payload: 'venn' },
          { cmd: 'insert-smartart', label: 'menuSmartArtMatrix', payload: 'matrix' },
          { cmd: 'insert-smartart', label: 'menuSmartArtPyramid', payload: 'pyramid' },
        ],
      },
      '---',
      { submenu: 'menuPicture', items: ['insert-picture'] },
      { submenu: 'menuAudio', items: ['insert-audio', '---', 'record-audio'] },
      { submenu: 'menuVideo', items: ['insert-video'] },
      'insert-equation',
      'insert-symbol',
      {
        submenu: 'menuShape',
        items: [
          { cmd: 'insert-shape', label: 'menuShapeRectangle', payload: 'rect' },
          { cmd: 'insert-shape', label: 'menuShapeRoundedRectangle', payload: 'roundRect' },
          { cmd: 'insert-shape', label: 'menuShapeTriangle', payload: 'triangle' },
          { cmd: 'insert-shape', label: 'menuShapeOval', payload: 'ellipse' },
          { cmd: 'insert-shape', label: 'menuShapeLine', payload: 'line' },
        ],
      },
      '---',
      { submenu: 'menu3dModels', items: ['insert-3d-model'] },
      '---',
      {
        submenu: 'menuZoom',
        items: [
          { cmd: 'insert-zoom', label: 'menuSummaryZoom', payload: 'summary' },
          { cmd: 'insert-zoom', label: 'menuSectionZoom', payload: 'section' },
          { cmd: 'insert-zoom', label: 'menuSlideZoom', payload: 'slide' },
        ],
      },
      '---',
      {
        submenu: 'menuActionButtons',
        items: [
          {
            cmd: 'insert-action-button',
            label: 'menuActionBackPrevious',
            payload: 'actionButtonBackPrevious',
          },
          {
            cmd: 'insert-action-button',
            label: 'menuActionForwardNext',
            payload: 'actionButtonForwardNext',
          },
          {
            cmd: 'insert-action-button',
            label: 'menuActionBeginning',
            payload: 'actionButtonBeginning',
          },
          { cmd: 'insert-action-button', label: 'menuActionEnd', payload: 'actionButtonEnd' },
          { cmd: 'insert-action-button', label: 'menuActionHome', payload: 'actionButtonHome' },
          {
            cmd: 'insert-action-button',
            label: 'menuActionInformation',
            payload: 'actionButtonInformation',
          },
          { cmd: 'insert-action-button', label: 'menuActionReturn', payload: 'actionButtonReturn' },
          { cmd: 'insert-action-button', label: 'menuActionMovie', payload: 'actionButtonMovie' },
          {
            cmd: 'insert-action-button',
            label: 'menuActionDocument',
            payload: 'actionButtonDocument',
          },
          { cmd: 'insert-action-button', label: 'menuActionSound', payload: 'actionButtonSound' },
          { cmd: 'insert-action-button', label: 'menuActionHelp', payload: 'actionButtonHelp' },
          { cmd: 'insert-action-button', label: 'menuActionCustom', payload: 'actionButtonBlank' },
        ],
      },
      'action-settings',
      '---',
      'insert-object',
      'hyperlink',
    ],
  },
  {
    label: 'menuFormat',
    items: [
      'font-dialog',
      'paragraph-dialog',
      '---',
      'columns-dialog',
      {
        submenu: 'menuAlignment',
        items: ['align-left', 'align-center', 'align-right', 'align-justify'],
      },
      '---',
      'pick-up-style',
      'apply-style',
      'animation-painter',
      '---',
      'replace-fonts',
      '---',
      'theme-colors',
      'slide-background',
      '---',
      'crop',
      '---',
      'format-object',
    ],
  },
  {
    label: 'menuArrange',
    items: [
      'bring-to-front',
      'send-to-back',
      'bring-forward',
      'send-backward',
      '---',
      'group',
      'ungroup',
      'regroup',
      '---',
      {
        submenu: 'menuRotateOrFlip',
        items: [
          'rotate-left',
          'rotate-right',
          'flip-horizontal',
          'flip-vertical',
          '---',
          { cmd: 'format-object', label: 'menuMoreRotationOptions', payload: 'size' },
        ],
      },
      {
        submenu: 'menuAlignOrDistribute',
        items: [
          { cmd: 'align-objects', label: 'menuAlignLeft', payload: 'left' },
          { cmd: 'align-objects', label: 'menuAlignCenter', payload: 'center-h' },
          { cmd: 'align-objects', label: 'menuAlignRight', payload: 'right' },
          { cmd: 'align-objects', label: 'menuAlignTop', payload: 'top' },
          { cmd: 'align-objects', label: 'menuAlignMiddle', payload: 'center-v' },
          { cmd: 'align-objects', label: 'menuAlignBottom', payload: 'bottom' },
          '---',
          { cmd: 'align-objects', label: 'menuDistributeHorizontally', payload: 'distribute-h' },
          { cmd: 'align-objects', label: 'menuDistributeVertically', payload: 'distribute-v' },
          '---',
          'align-to-slide',
          'align-selected-objects',
        ],
      },
      '---',
      'selection-pane',
    ],
  },
  {
    label: 'menuTools',
    items: ['spelling', 'thesaurus', 'translate', 'proofing-language', 'autocorrect-options'],
  },
  {
    label: 'menuSlideShow',
    items: [
      'play-from-start',
      'play-from-current',
      '---',
      { submenu: 'menuCustomSlideShow', items: ['custom-shows'] },
      '---',
      'presenter-view',
      'rehearse-timings',
      'record-slide-show',
      '---',
      'hide-slide',
      'set-up-show',
    ],
  },
  { label: 'menuWindow', role: 'window', items: [{ slot: 'window-items' }] },
] as const satisfies readonly MenuTop[]
