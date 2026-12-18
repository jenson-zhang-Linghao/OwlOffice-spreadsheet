export interface FilterSortJson {
  ci: number;
  order: "asc" | "desc";
  applied?: boolean;
}

export class FilterSort {
  constructor(
    public ci: number,
    public order: "asc" | "desc",
    public applied = false,
  ) {}

  static fromJson(json: FilterSortJson): FilterSort {
    return new FilterSort(json.ci, json.order === "desc" ? "desc" : "asc", json.applied);
  }

  getData(): FilterSortJson {
    return { ci: this.ci, order: this.order, ...(this.applied && { applied: true }) };
  }
}
