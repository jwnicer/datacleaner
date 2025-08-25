import type { DataRow, ColumnConfig, Issue, Rule } from './types';

const isNil = (value: any): value is null | undefined => value === null || value === undefined || String(value).trim() === '';

const validateEmail = (email: string) => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
const validateUrl = (url: string) => {
  try {
    new URL(url);
    return true;
  } catch (_) {
    return false;
  }
};

function applyValidationRule(value: any, rule: Rule, allValues: any[]): string | null {
  const strValue = String(value);

  switch (rule.type) {
    case 'required':
      return isNil(value) ? "Value is required" : null;
    case 'valid_email':
      return !isNil(value) && !validateEmail(strValue) ? "Invalid email format" : null;
    case 'valid_url':
      return !isNil(value) && !validateUrl(strValue) ? "Invalid URL format" : null;
    case 'number_range': {
      if (isNil(value)) return null;
      const num = Number(value);
      if (isNaN(num)) return "Value is not a number for range check";
      const { min, max } = rule.params || {};
      if (min !== undefined && num < Number(min)) return `Value must be >= ${min}`;
      if (max !== undefined && num > Number(max)) return `Value must be <= ${max}`;
      return null;
    }
    case 'unique': {
        const occurrences = allValues.filter(v => v === value).length;
        return occurrences > 1 ? `Value "${value}" is not unique` : null;
    }
    case 'match_regex': {
      if(isNil(value) || !rule.params?.pattern) return null;
      try {
        const regex = new RegExp(rule.params.pattern);
        return !regex.test(strValue) ? `Value does not match pattern: ${rule.params.pattern}` : null;
      } catch (e) {
        return `Invalid regex pattern: ${rule.params.pattern}`;
      }
    }
    default:
      return null;
  }
}

export function validateData(data: DataRow[], columns: ColumnConfig[]): Issue[] {
  const issues: Issue[] = [];
  const columnValueCache: Record<string, any[]> = {};

  columns.forEach(col => {
    columnValueCache[col.name] = data.map(row => row[col.name]);
  })

  data.forEach((row, rowIndex) => {
    columns.forEach(col => {
      const value = row[col.name];
      col.rules.forEach(rule => {
        const allValues = columnValueCache[col.name];
        const errorMessage = applyValidationRule(value, rule, allValues);
        if (errorMessage) {
          issues.push({
            rowIndex,
            column: col.name,
            value,
            message: errorMessage,
          });
        }
      });
    });
  });

  return issues;
}


function applyCleaningRule(value: any, rule: Rule): any {
    if (isNil(value) && rule.type !== 'required') return value;
    let strValue = String(value);

    switch(rule.type) {
        case 'trim_whitespace':
            return strValue.trim();
        case 'normalize_whitespace':
            return strValue.replace(/\s+/g, ' ');
        case 'lowercase':
            return strValue.toLowerCase();
        case 'uppercase':
            return strValue.toUpperCase();
        case 'title_case':
            return strValue.toLowerCase().replace(/\b\w/g, s => s.toUpperCase());
        case 'cast_to_numeric': {
            const num = Number(strValue.trim());
            return isNaN(num) ? value : num;
        }
        case 'parse_date': {
            const date = new Date(strValue.trim());
            return isNaN(date.getTime()) ? value : date.toISOString();
        }
        default:
            return value;
    }
}


export function cleanData(data: DataRow[], columns: ColumnConfig[]): DataRow[] {
    return data.map(row => {
        const newRow = { ...row };
        columns.forEach(col => {
            let currentValue = row[col.name];
            col.rules.forEach(rule => {
                currentValue = applyCleaningRule(currentValue, rule);
            });
            newRow[col.name] = currentValue;
        });
        return newRow;
    });
}
