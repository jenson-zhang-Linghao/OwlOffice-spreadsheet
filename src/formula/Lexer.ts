import type { Token, TokenType } from "./Token";
import { indexAt } from "../shared/alphabet";

const SINGLE: Record<string, TokenType> = {
  ",": "COMMA",
  ":": "COLON",
  "(": "LPAREN",
  ")": "RPAREN",
  "+": "PLUS",
  "-": "MINUS",
  "*": "MUL",
  "/": "DIV",
  "^": "POWER",
  "%": "PERCENT",
  "％": "PERCENT",
  "&": "AMP",
};
const NUMBER = /(?:\d+(?:\.\d*)?|\.\d+)(?:E[+-]?\d+)?/iy;
const ERROR = /#(?:DIV\/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|N\/A|SPILL!|CALC!|CIRCLE!)/iy;

export class Lexer {
  private i = 0;

  constructor(private readonly src: string) {}

  tokenize(): Token[] {
    const tokens: Token[] = [];
    while (this.i < this.src.length) {
      const ch = this.src[this.i];
      if (/\s/.test(ch)) {
        this.i += 1;
        continue;
      }
      if (ch === '"') {
        tokens.push(this.readString());
        continue;
      }
      if (ch === "'") {
        tokens.push(this.readQuotedSheet());
        continue;
      }
      if (ch === "#") {
        ERROR.lastIndex = this.i;
        const match = ERROR.exec(this.src);
        if (match) {
          tokens.push({ type: "ERROR", value: match[0].toUpperCase() });
          this.i = ERROR.lastIndex;
        } else {
          tokens.push({ type: "HASH", value: "#" });
          this.i += 1;
        }
        continue;
      }
      if (ch === "!") {
        tokens.push({ type: "BANG", value: "!" });
        this.i += 1;
        continue;
      }
      if (isDigit(ch) || (ch === "." && isDigit(this.src[this.i + 1] ?? ""))) {
        tokens.push(this.readNumber());
        continue;
      }
      if (isLetter(ch) || ch === "$" || ch === "_") {
        tokens.push(this.readNameOrRef());
        continue;
      }
      if (ch === ">" || ch === "<" || ch === "=") {
        tokens.push(this.readCompare());
        continue;
      }
      const type = SINGLE[ch];
      if (type) {
        tokens.push({ type, value: ch });
        this.i += 1;
        continue;
      }
      throw new Error(`unexpected '${ch}'`);
    }
    tokens.push({ type: "EOF", value: "" });
    return tokens;
  }

  private readQuotedSheet(): Token {
    this.i += 1;
    let value = "";
    while (this.i < this.src.length) {
      const ch = this.src[this.i];
      if (ch === "'") {
        if (this.src[this.i + 1] === "'") {
          value += "'";
          this.i += 2;
          continue;
        }
        this.i += 1;
        return { type: "SHEET", value };
      }
      value += ch;
      this.i += 1;
    }
    throw new Error("unterminated sheet name");
  }

  private readString(): Token {
    this.i += 1;
    let value = "";
    while (this.i < this.src.length) {
      const ch = this.src[this.i++];
      if (ch === '"') {
        if (this.src[this.i] !== '"') return { type: "STRING", value };
        this.i += 1;
      }
      value += ch;
    }
    throw new Error("unterminated string");
  }

  private readNumber(): Token {
    NUMBER.lastIndex = this.i;
    const value = NUMBER.exec(this.src)![0];
    this.i = NUMBER.lastIndex;
    return { type: "NUMBER", value };
  }

  private readNameOrRef(): Token {
    let value = "";
    while (this.i < this.src.length) {
      const ch = this.src[this.i];
      if (isLetter(ch) || isDigit(ch) || ch === "$" || ch === "_" || ch === ".") {
        value += ch;
        this.i += 1;
      } else {
        break;
      }
    }
    const clean = value.replaceAll("$", "");
    const address = /^([A-Z]{1,3})(\d{1,7})$/i.exec(clean);
    if (address && indexAt(address[1]) < 16384 && Number(address[2]) >= 1 && Number(address[2]) <= 1048576) {
      return { type: "REF", value: value.toUpperCase() };
    }
    return { type: "NAME", value: clean.toUpperCase() };
  }

  private readCompare(): Token {
    const ch = this.src[this.i];
    const next = this.src[this.i + 1] ?? "";
    if (ch === ">" && next === "=") {
      this.i += 2;
      return { type: "GE", value: ">=" };
    }
    if (ch === "<" && next === "=") {
      this.i += 2;
      return { type: "LE", value: "<=" };
    }
    if (ch === "<" && next === ">") {
      this.i += 2;
      return { type: "NE", value: "<>" };
    }
    this.i += 1;
    if (ch === ">") {
      return { type: "GT", value: ">" };
    }
    if (ch === "<") {
      return { type: "LT", value: "<" };
    }
    return { type: "EQ", value: "=" };
  }
}

function isDigit(ch: string): boolean {
  return ch >= "0" && ch <= "9";
}

function isLetter(ch: string): boolean {
  return /\p{L}/u.test(ch);
}
