export type Run = { text: string; b?: boolean; i?: boolean; code?: boolean; strike?: boolean; href?: string };
export type Para = { runs: Run[]; level: number; list: "bullet" | "number" | "none" };
export type Block =
  | { kind: "text"; paras: Para[] }
  | { kind: "table"; rows: Run[][][] }
  | { kind: "image"; src: string; alt: string };
export type Slide = { kind: "title" | "section" | "content"; title: Run[]; subtitle?: string; blocks: Block[]; notes: string[] };
