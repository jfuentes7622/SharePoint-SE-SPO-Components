import { DataRow, DataSetDefinition, FieldDefinition, dataKey } from './engine';
import { normalizedDataValue } from './dataEngine';

export interface CapturedDataItem { id: number; title: string; row: DataRow; }
export interface DataCaptureItem extends CapturedDataItem {
  key: string; status: 'New' | 'Changed' | 'Unchanged';
}
export interface DataCaptureReview {
  site: string; listId: string; listTitle: string; listUrl: string; reportedCount: number;
  datasetCount: number; items: DataCaptureItem[]; datasetOnly: DataRow[];
}
export function reconcileCapturedData(items: CapturedDataItem[], dataset: DataSetDefinition, fields: FieldDefinition[]): {
  items: DataCaptureItem[]; datasetOnly: DataRow[];
} {
  const keys: string[] = [];
  const result = items.map(item => {
    const key = dataKey(item.row.values[dataset.keyFieldId]);
    if (keys.indexOf(key) >= 0) { throw new Error('The live list returned duplicate matching keys. Refresh and verify the source list.'); }
    keys.push(key);
    const existing = dataset.rows.filter(row => dataKey(row.values[dataset.keyFieldId]) === key)[0];
    const changed = existing && fields.some(field =>
      Object.prototype.hasOwnProperty.call(item.row.values, field.id) &&
      normalizedDataValue(item.row.values[field.id], field) !== normalizedDataValue(existing.values[field.id], field));
    const status: DataCaptureItem['status'] = !existing ? 'New' : changed ? 'Changed' : 'Unchanged';
    return { ...item, key: String(item.row.values[dataset.keyFieldId]), status };
  });
  return { items: result, datasetOnly: dataset.rows.filter(row => keys.indexOf(dataKey(row.values[dataset.keyFieldId])) < 0) };
}
