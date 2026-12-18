export interface LayoutBox {
  left: number
  top: number
  width: number
  height: number
}

export interface PictureFragment {
  /** The original document position, including the paragraph's opening token. */
  from: number
  to: number
  box: LayoutBox
}
