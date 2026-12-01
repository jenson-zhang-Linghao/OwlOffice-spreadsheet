export interface PrintAxisItem {
  index: number;
  offset: number;
  size: number;
}

export interface PrintPage {
  sri: number;
  sci: number;
  eri: number;
  eci: number;
  scrollX: number;
  scrollY: number;
  scale: number;
  rows: PrintAxisItem[];
  columns: PrintAxisItem[];
  titleRows: PrintAxisItem[];
  titleColumns: PrintAxisItem[];
}
