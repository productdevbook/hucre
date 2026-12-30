// What an opened workbook holds that the model has no field for. Symbol keys travel
// with object spreads, so copies keep them without appearing in the public types.

/** On a CellStyle: the named style and pivot button of its cell format. */
export const KEPT_XF: unique symbol = Symbol("keptXf")
/** On a Cell: `<f ca="1">`. */
export const CALC_ALWAYS: unique symbol = Symbol("calcAlways")
/** On a RowDef: a row height Excel measured rather than one the user set. */
export const AUTO_HEIGHT: unique symbol = Symbol("autoHeight")

export interface KeptXf {
  /** The opened workbook `xfId` indexes; it means nothing in another one. */
  owner: object
  xfId: number
  pivotButton: boolean
}

export type Kept<T> = T & {
  [KEPT_XF]?: KeptXf
  [CALC_ALWAYS]?: true
  [AUTO_HEIGHT]?: number
}
