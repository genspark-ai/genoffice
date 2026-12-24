import type { QuickWords } from './words'

// the grammar in strings-voice-quick.ts takes the many ways of saying the first eleven
export default {
  next: ['下一頁'],
  previous: ['上一頁'],
  down: ['向下捲動'],
  up: ['向上捲動'],
  start: ['回到開頭'],
  end: ['翻到結尾'],
  zoomIn: ['放大頁面'],
  zoomOut: ['縮小頁面'],
  zoomFit: ['適合寬度'],
  undo: ['復原'],
  redo: ['取消復原'],
  home: ['回到首頁', '返回首頁', '返回到首頁', '回首頁', '回到主頁', '返回主頁', '回到主畫面'],
  again: ['再來一次', '再來一遍', '再來'],
  save: ['儲存', '儲存檔案'],
  copy: ['複製'],
  paste: ['貼上'],
  selectAll: ['全選', '全部選取', '選取全部'],
  newTab: ['新分頁', '開新分頁'],
  reload: ['重新整理', '重新載入'],
  page: [],
  before: ['請', '麻煩', '幫我', '給我', '繼續'],
  after: ['一下', '吧', '看一下', '看看'],
} satisfies QuickWords
