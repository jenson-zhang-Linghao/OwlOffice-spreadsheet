import { matchesWildcard } from "../formula/functions";

export const CUSTOM_OPERATORS = ["equal", "notEqual", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual"];

export function isCustomFilter(operator?: string): boolean {
  return operator === "custom-and" || operator === "custom-or";
}

// A custom filter stores one or two alternating operator/value pairs.
export function matchesFilter(value: string | number, operator: string, target: string): boolean {
  if (operator === "equal" || operator === "notEqual") {
    const equal = typeof value === "number" && target.trim() !== "" && Number.isFinite(Number(target))
      ? value === Number(target) : matchesWildcard(String(value), target);
    return operator === "equal" ? equal : !equal;
  }
  if (value === "") return false;
  const numeric = target.trim() !== "" && Number.isFinite(Number(target));
  if (numeric && !Number.isFinite(Number(value))) return false;
  const diff = numeric ? Number(value) - Number(target) : String(value).localeCompare(target, "zh-CN", { sensitivity: "base" });
  if (operator === "greaterThan") return diff > 0;
  if (operator === "greaterThanOrEqual") return diff >= 0;
  if (operator === "lessThan") return diff < 0;
  if (operator === "lessThanOrEqual") return diff <= 0;
  return false;
}

export interface FilterConditionJson {
  ci: number;
  operator: string;
  value: string[];
}

export class FilterCondition {
  constructor(
    public ci: number,
    public operator: string,
    public value: string[],
  ) {}

  static fromJson(json: FilterConditionJson): FilterCondition {
    const value = Array.isArray(json.value) ? json.value.map(String) : [];
    return new FilterCondition(json.ci, json.operator || "in", value);
  }

  matches(value: string | number): boolean {
    const [op, target, op2, target2] = this.value;
    const first = matchesFilter(value, op, target);
    if (!op2) return first;
    return this.operator === "custom-and" ? first && matchesFilter(value, op2, target2)
      : first || matchesFilter(value, op2, target2);
  }

  includes(text: string): boolean {
    if (this.operator === "all") {
      return true;
    }
    if (this.operator === "in" || this.operator === "value-in") {
      return this.value.includes(text);
    }
    return false;
  }

  getData(): FilterConditionJson {
    return { ci: this.ci, operator: this.operator, value: [...this.value] };
  }
}
