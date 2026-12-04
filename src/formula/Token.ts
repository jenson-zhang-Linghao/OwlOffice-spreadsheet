export type TokenType =
  | "NUMBER"
  | "STRING"
  | "ERROR"
  | "REF"
  | "SHEET"
  | "BANG"
  | "HASH"
  | "NAME"
  | "COMMA"
  | "COLON"
  | "LPAREN"
  | "RPAREN"
  | "PLUS"
  | "MINUS"
  | "MUL"
  | "DIV"
  | "POWER"
  | "PERCENT"
  | "AMP"
  | "EQ"
  | "NE"
  | "GT"
  | "GE"
  | "LT"
  | "LE"
  | "EOF";

export interface Token {
  type: TokenType;
  value: string;
}
