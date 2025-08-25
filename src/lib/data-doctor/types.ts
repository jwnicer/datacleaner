export type DataType = "string" | "number" | "integer" | "date" | "boolean" | "email" | "url";

export const dataTypes: DataType[] = ["string", "number", "integer", "date", "boolean", "email", "url"];

export type RuleType = 
  | "required" 
  | "trim_whitespace" 
  | "normalize_whitespace" 
  | "lowercase" 
  | "uppercase" 
  | "title_case" 
  | "valid_email" 
  | "valid_url" 
  | "cast_to_numeric"
  | "number_range"
  | "parse_date"
  | "unique"
  | "match_regex";

export type Rule = {
  id: string;
  type: RuleType;
  params?: any; 
};

export interface ColumnConfig {
  id: string;
  name: string;
  dataType: DataType;
  rules: Rule[];
}

export type DataRow = Record<string, any>;

export interface Issue {
  rowIndex: number;
  column: string;
  value: any;
  message: string;
}
