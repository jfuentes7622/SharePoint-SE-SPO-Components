export interface IGeneratedValue { formula: string; }
export interface IGeneratedColumn {
  fieldName: string;
  type: string;
  maxLength?: number;
  readOnly?: boolean;
  hidden?: boolean;
  required?: boolean;
  defaultValue?: string;
}
export interface IGeneratedField {
  fieldName: string;
  generatedValue?: IGeneratedValue;
  config?: { maxLength?: number };
  required?: any;
}
export interface IGeneratedRule {
  fieldName: string;
  formula: string;
  maxLength?: number;
  required?: boolean;
}
export interface IGeneratedPlan {
  sources: string[];
  targets: Array<{ column: IGeneratedColumn }>;
}
export function rulesFromFields(fields: IGeneratedField[]): IGeneratedRule[];
export function compile(columns: IGeneratedColumn[], rules: IGeneratedRule[]): IGeneratedPlan;
export function evaluate(plan: IGeneratedPlan, values: { [fieldName: string]: any }): { [fieldName: string]: string };
export function insertField(formula: string, fieldName: string, start?: number, end?: number): string;
