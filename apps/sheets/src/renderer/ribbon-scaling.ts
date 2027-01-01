/// The order in which Excel for Mac shrinks each ribbon tab as its window
/// narrows, recorded from Excel 16 at 100px steps from 1700px down to 700px
/// and mapped onto this ribbon's groups (keyed by their i18n label keys).
/// ribbon-fit applies the steps in this order and stops once the band fits;
/// a step that would not narrow its group is skipped. Groups Excel never
/// shrinks are absent: they hold their size until the generic fallback (the
/// rightmost groups first) has to step in.
///
/// - `rows`: the group's tall buttons become small labelled rows
/// - `icons`: labelled buttons and rows keep only their icons
/// - `fold`: the group collapses into one button that drops it down

export type ScalingStep = 'rows' | 'icons' | 'fold'

export const RIBBON_SCALING: Readonly<
  Record<string, readonly (readonly [group: string, step: ScalingStep])[]>
> = {
  Home: [
    ['appGroupEditing', 'icons'],
    ['appGroupCells', 'rows'],
    ['appGroupAlignment', 'icons'],
    ['appGroupStyles', 'rows'],
    ['appGroupEditing', 'fold'],
    ['appGroupCells', 'fold'],
    ['appGroupNumber', 'fold'],
    ['appGroupAlignment', 'fold'],
    ['appGroupFont', 'fold'],
    ['appGroupClipboard', 'fold'],
    // GenOffice's own lead group stays whole the longest
  ],
  Insert: [
    ['appGroupIllustrations', 'rows'],
    ['appGroupText', 'rows'],
    ['appGroupIllustrations', 'icons'],
    ['appGroupFilters', 'rows'],
    ['appGroupText', 'icons'],
    ['appGroupText', 'fold'],
    ['appGroupSymbols', 'fold'],
    ['appGroupTables', 'fold'],
    ['appGroupIllustrations', 'fold'],
  ],
  'Page Layout': [
    ['appGroupThemes', 'icons'],
    ['appGroupThemes', 'fold'],
    ['appGroupSheetOptions', 'fold'],
    ['appGroupScaleToFit', 'fold'],
  ],
  // Excel drops the Function Library's labels one column at a time; here the
  // step takes them all at once, so it waits until Defined Names has folded
  Formulas: [
    ['appGroupCalculation', 'icons'],
    ['appGroupFunctionLibrary', 'rows'],
    ['appGroupDefinedNames', 'fold'],
    ['appGroupFunctionLibrary', 'icons'],
    ['appGroupFormulaAuditing', 'fold'],
  ],
  Data: [
    ['appGroupOutline', 'icons'],
    ['appGroupGetData', 'icons'],
    ['appQueriesConnections', 'icons'],
    ['appGroupOutline', 'fold'],
    ['appGroupSortFilter', 'icons'],
    // Keep the labels on the similar duplicate commands as long as space allows.
    ['appGroupDataTools', 'rows'],
    ['appGroupDataTools', 'icons'],
    ['appGroupDataTools', 'fold'],
    ['appGroupSortFilter', 'fold'],
  ],
  Review: [
    ['appGroupComments', 'rows'],
    ['appGroupProofing', 'rows'],
    ['appGroupComments', 'icons'],
    ['appGroupProtection', 'fold'],
    ['appGroupComments', 'fold'],
    ['appGroupProofing', 'fold'],
  ],
  View: [
    ['appGroupShow', 'fold'],
    ['appGroupWorkbookViews', 'rows'],
    ['appGroupWindow', 'fold'],
    ['appGroupWorkbookViews', 'fold'],
  ],
}
