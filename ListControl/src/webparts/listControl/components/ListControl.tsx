import * as React from 'react';
import { SPHttpClient } from '@microsoft/sp-http';
import { publishOperation } from '../../../../../scripts/control-operation-events';
import * as strings from 'ListControlWebPartStrings';
import { DateTime24HourInput } from './DateTime24HourInput';
import { ILibraryFolder, resolveNowExpression, documentUrl, loadLibraryDocuments, loadAncestorFolders, loadLibraryFolders, loadChildFolders, detectDocumentLibrary, folderLevel, folderDocuments, folderDocumentCount, nearestFolder, defaultLibraryViewId, validateLibraryFilterJson } from './LibraryBrowser';
import './ListControl.css';

export interface IListControlViewOption {
  key: string;
  text: string;
  isDefault?: boolean;
}

export interface IListControlColumnConfiguration {
  fieldName: string;
  displayName: string;
  width?: string;
}

export interface IListControlProps {
  context: any;
  listName: string;
  defaultViewId: string;
  views: IListControlViewOption[];
  viewColumns: IListControlColumnConfiguration[];
  groupingJson?: string;
  pageSize: number;
  fetchBatchSize: number;
  isEditMode: boolean;
  showViewSelector: boolean;
  showViewAsDropdown: boolean;
  showRefresh: boolean;
  matchingDocumentFolders?: boolean;
  libraryLoadingMode?: string;
  showAdd: boolean;
  showEdit: boolean;
  showView: boolean;
  showDelete: boolean;
  showLinkToItem: boolean;
  linkOpenBehavior: string;
  linkTargetPageUrl: string;
  linkTargetIdParam: string;
  includeReturnUrlParam: boolean;
  enableDiagnostics: boolean;
  bodyTextColor: string;
  bodyFontFamily: string;
  bodyFontSize: string;
  bodyFontStyle: string;
  bodyFontBold: boolean;
  bodyTextAlign: string;
  dateDisplayFormat: string;
  dateCustomFormat?: string;
  dateCustomFormatCase?: string;
  timeDisplayFormat: string;
  timeMinuteIncrement: number;
  timeCustomFormat?: string;
  timeCustomFormatCase?: string;
  selectedTextColor: string;
  selectedBackgroundColor: string;
  selectedFontStyle: string;
  selectedFontBold: boolean;
  headerTextColor: string;
  headerBackgroundColor: string;
  headerFontFamily: string;
  headerFontSize: string;
  headerFontStyle: string;
  headerFontBold: boolean;
  headerTextAlign: string;
  tableBackgroundColor: string;
  tableBorderColor: string;
  tableBorderWidth: string;
  tableCornerStyle: string;
  tableCornerRadius: number;
  tableRowLineWidth: number;
  cornerStyle: string;
  cornerRadius: number;
  alternateRowShading: boolean;
  alternateRowShadingColor: string;
  buttonTextColor: string;
  buttonBackgroundColor: string;
  buttonFontFamily: string;
  buttonFontSize: string;
  buttonFontStyle: string;
  buttonFontBold: boolean;
  buttonCornerStyle: string;
  buttonCornerRadius: number;
  buttonDisplayMode: string;
  webpartBackgroundColor: string;
  webpartBorderColor: string;
  webpartBorderWidth: number;
  filterJson?: string;
  externalFilterJson?: string;
  externalSearchExecutionMode?: string;
  conditionalStyleJson?: string;
  onSelectionChange: (itemId: number, mode: string) => void;
  navigationTargetInstanceId?: string;
  onNavigateToTarget?: () => void;
  onFilteredCountChange: (count: number) => void;
}

export interface IListFieldDefinition {
  Name: string;
  RealFieldName?: string;
  DisplayName?: string;
  TypeAsString?: string;
  DisplayFormat?: number;
  Choices?: string[];
  LookupList?: string;
  LookupField?: string;
  AllowMultipleValues?: boolean;
  Hidden?: string | boolean;
  ConfiguredWidth?: string;
  RuntimeFilterOnly?: boolean;
}

export interface IFilterOption {
  value: string;
  text: string;
}

interface IListFieldMetadata {
  typeAsString: string;
  displayFormat: number;
  choices: string[];
  lookupList: string;
  lookupField: string;
  allowMultiple: boolean;
}

interface IListGroupingConfig {
  enabled: boolean;
  field1: string;
  field2: string;
  collapsedByDefault: boolean;
  showCount: boolean;
}

interface IListRowGroup {
  key: string;
  label: string;
  rows: any[];
  subGroups: IListRowGroup[];
}

export interface IListControlState {
  libraryDocuments?: any[];
  libraryRoot?: string;
  libraryFolder?: string;
  libraryFolderLoaded?: string;
  libraryFolderScoped?: boolean;
  libraryViewFlat?: boolean;
  libraryFolders?: ILibraryFolder[];
  libraryNotice?: string;
  libraryError?: string;
  selectedViewId: string;
  fields: IListFieldDefinition[];
  rows: any[];
  loading: boolean;
  loadingMore: boolean;
  nextPageHref: string;
  error: string | null;
  selectedItemId: number;
  selectedMode: string;
  navigationError: string;
  deleting: boolean;
  sortFieldName: string;
  sortDirection: 'asc' | 'desc' | '';
  activeFilterFieldName: string;
  filterPopoverStyle: any;
  activeFilterIsDate: boolean;
  activeFilterIsMultiSelect: boolean;
  activeFilterCompareDateOnly: boolean;
  activeFilterFieldType: string;
  activeFilterOptions: IFilterOption[];
  activeFilterOptionsLoading: boolean;
  activeFilterOptionsError: string;
  draftFilterOperator: FilterOperator;
  draftFilterValue: string;
  draftFilterValues: string[];
  draftFilterEndValue: string;
  datePickerTarget: 'start' | 'end' | '';
  datePickerMonth: string;
  columnFilters: { [fieldName: string]: IColumnFilter };
  currentPage: number;
  collapsedGroupKeys: { [groupKey: string]: boolean };
  displayFormUrl: string;
  displayFormLoading: boolean;
  displayFormError: string;
  embeddedByReportForms: boolean;
  runtimeFilterJson: string;
  runtimeConfigOwner: string;
  attachmentCountsByItemId: { [itemId: number]: number };
  showScrollArrows: boolean;
  scrollArrowTop: number;
  scrollArrowLeft: number;
  scrollArrowRight: number;
  attachmentDialogOpen: boolean;
  attachmentDialogFiles: IAttachmentInfo[];
  attachmentDialogLoading: boolean;
  attachmentDialogError: string;
  attachmentPreviewUrl: string;
  attachmentPreviewName: string;
}

export interface IAttachmentInfo {
  fileName: string;
  serverRelativeUrl: string;
}

export type FilterOperator = 'eq' | 'ne' | 'contains' | 'notcontains' | 'startswith' | 'endswith' | 'gt' | 'ge' | 'lt' | 'le';

export interface IColumnFilter {
  operator: FilterOperator;
  value: any;
  endValue?: string;
  compareDateOnly?: boolean;
}

interface IPresetFilterCondition {
  field: string;
  operator?: string;
  logical?: string;
  valueType?: string;
  value: any;
}

type ConditionalScope = 'row' | 'column';

interface IConditionalStyleDefinition {
  backgroundColor?: string;
  color?: string;
  borderColor?: string;
  borderStyle?: string;
  borderWidth?: string;
  borderRadius?: string;
  fontFamily?: string;
  fontSize?: string;
  fontStyle?: string;
  fontWeight?: string;
  textAlign?: string;
}

interface IConditionalStyleCondition {
  field: string;
  operator: FilterOperator;
  logical: 'and' | 'or';
  valueType?: string;
  value: string;
}

interface IConditionalStyleRule {
  key: string;
  scope: ConditionalScope;
  applyField: string;
  enabled: boolean;
  priority: number;
  sourceOrder: number;
  style: IConditionalStyleDefinition;
  conditions: IConditionalStyleCondition[];
}

interface IResolvedConditionalStyle {
  rowStyle: React.CSSProperties;
  columnStylesByFieldKey: { [fieldKey: string]: React.CSSProperties };
}

var LIST_CONTROL_REFRESH_EVENT = 'spse:listcontrol-refresh';
var LIST_CONTROL_RUNTIME_CONFIG_EVENT = 'spse:listcontrol-runtime-config';
var LIST_CONTROL_RUNTIME_CONFIG_REQUEST_EVENT = 'spse:listcontrol-runtime-config-request';

function escapeODataText(value: string): string {
  return value.replace(/'/g, "''");
}

function toPositiveInt(value: any): number {
  var parsed = parseInt(String(value || ''), 10);
  return !isNaN(parsed) && parsed > 0 ? parsed : 0;
}

function formatString(template: string, value: string | number): string {
  return template.replace('{0}', String(value));
}

function tryParseObject(value: any): any {
  if (!value || typeof value !== 'string') {
    return value;
  }

  try {
    return JSON.parse(value);
  } catch (_error) {
    return value;
  }
}

function decodeHtmlEntities(value: string): string {
  if (value.indexOf('&') < 0 || typeof document === 'undefined') {
    return value;
  }
  var decoder = document.createElement('textarea');
  decoder.innerHTML = value;
  return decoder.value;
}

function getSerializedDisplayValue(value: string): string {
  var propertyNames = ['DisplayName', 'displayName', 'Title', 'title', 'LookupValue', 'lookupValue', 'Name', 'name', 'Email', 'email'];
  for (var i = 0; i < propertyNames.length; i += 1) {
    var escapedName = propertyNames[i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    var expression = new RegExp('["\\\']' + escapedName + '["\\\']\\s*:\\s*(["\\\'])([\\s\\S]*?)\\1\\s*(?=,|})');
    var match = expression.exec(value);
    if (match && match[2]) {
      return match[2].replace(/\\(["'\\])/g, '$1');
    }
  }
  return '';
}

function toArray(value: any): any[] {
  var parsed = tryParseObject(value);

  if (!parsed) {
    return [];
  }

  if (Array.isArray(parsed)) {
    return parsed;
  }

  if (Array.isArray(parsed.results)) {
    return parsed.results;
  }

  return [];
}

function trimGuidBraces(value: string): string {
  return String(value || '').replace(/^[{]/, '').replace(/[}]$/, '');
}

function appendQueryParam(url: string, key: string, value: string): string {
  var hash = '';
  var base = url;
  var hashIndex = url.indexOf('#');
  if (hashIndex >= 0) {
    base = url.substring(0, hashIndex);
    hash = url.substring(hashIndex);
  }

  var separator = base.indexOf('?') >= 0 ? '&' : '?';
  return base + separator + encodeURIComponent(key) + '=' + encodeURIComponent(value) + hash;
}

function isWorkbenchUrl(url: string): boolean {
  return /\/_layouts\/15\/workbench\.aspx/i.test(String(url || ''));
}

function getQueryParam(url: string, paramName: string): string {
  var queryIndex = url.indexOf('?');
  if (queryIndex < 0) {
    return '';
  }

  var hashIndex = url.indexOf('#', queryIndex);
  var query = hashIndex >= 0 ? url.substring(queryIndex + 1, hashIndex) : url.substring(queryIndex + 1);
  var parts = query.split('&');
  for (var i = 0; i < parts.length; i += 1) {
    var pair = parts[i].split('=');
    if (pair.length < 1) {
      continue;
    }

    var key = decodeURIComponent(String(pair[0] || '')).toLowerCase();
    if (key === paramName.toLowerCase()) {
      return decodeURIComponent(String(pair[1] || ''));
    }
  }

  return '';
}

function stripQueryAndHash(url: string): string {
  var result = String(url || '');
  var hashIndex = result.indexOf('#');
  if (hashIndex >= 0) {
    result = result.substring(0, hashIndex);
  }
  var queryIndex = result.indexOf('?');
  if (queryIndex >= 0) {
    result = result.substring(0, queryIndex);
  }
  return result;
}

function resolveEmbeddedPageUrl(url: string): string {
  var source = String(url || '').trim();
  if (!source) {
    return '';
  }

  // First choice: explicit Source/source parameter.
  var fromSource = getQueryParam(source, 'source') || getQueryParam(source, 'Source');
  if (fromSource && /\.aspx/i.test(fromSource)) {
    return fromSource;
  }

  // Second choice: id parameter used by SharePoint wrapper pages.
  var fromId = getQueryParam(source, 'id') || getQueryParam(source, 'Id') || getQueryParam(source, 'ID');
  if (fromId && /\.aspx/i.test(fromId)) {
    return fromId;
  }

  return '';
}

function isSharePointWrapperUrl(url: string): boolean {
  return /\/_layouts\/15\/(sharepoint|onedrive|doc)\.aspx/i.test(String(url || ''));
}

function extractRenderRowsAndFields(data: any): { rows: any[]; fields: IListFieldDefinition[]; nextHref: string } {
  var directData = data && data.d && data.d.RenderListDataAsStream
    ? data.d.RenderListDataAsStream : data;
  var responseData = tryParseObject(directData) || {};
  var schema = tryParseObject(responseData.ListSchema) || tryParseObject(responseData.Schema) || {};
  var listData = tryParseObject(responseData.ListData) || responseData;
  var rows = toArray(responseData.Row);

  if (rows.length === 0) {
    rows = toArray(responseData.Rows);
  }

  if (rows.length === 0) {
    rows = toArray(listData.Row);
  }

  if (rows.length === 0) {
    rows = toArray(listData.Rows);
  }

  if (rows.length === 0) {
    rows = toArray(data && data.d && data.d.Row);
  }

  var fields = toArray(schema.Field);
  if (fields.length === 0) {
    fields = toArray(responseData.Field);
  }

  return {
    rows: rows,
    fields: fields,
    nextHref: String(listData.NextHref || responseData.NextHref || '')
  };
}

function isSystemItemKey(key: string): boolean {
  if (!key) {
    return true;
  }

  return key.indexOf('__') === 0 || key === 'odata.editLink' || key === 'odata.id' || key === 'odata.type' || key === 'GUID';
}

function normalizeViewFieldNames(value: any): string[] {
  var items = toArray(value);
  var names: string[] = [];

  for (var i = 0; i < items.length; i += 1) {
    var candidate = String(items[i] || '');
    if (!candidate) {
      continue;
    }

    if (names.indexOf(candidate) < 0) {
      names.push(candidate);
    }
  }

  return names;
}

function isExpandableFieldType(typeAsString: string): boolean {
  var normalized = String(typeAsString || '').trim();
  return normalized === 'User' || normalized === 'UserMulti' || normalized === 'Lookup' || normalized === 'LookupMulti';
}

function joinClassNames(classes: string[]): string {
  return classes.filter(function(className: string) {
    return !!className;
  }).join(' ');
}

function normalizeFilterOperator(value: any): FilterOperator {
  var normalized = String(value || '').trim().toLowerCase().replace(/\s+/g, '');
  if (normalized === 'eq' || normalized === 'ne' || normalized === 'contains' || normalized === 'notcontains' || normalized === 'startswith' || normalized === 'endswith' || normalized === 'gt' || normalized === 'ge' || normalized === 'lt' || normalized === 'le') {
    return normalized as FilterOperator;
  }

  return 'contains';
}

function normalizeFilterLogical(value: any): 'and' | 'or' {
  return String(value || '').trim().toLowerCase() === 'or' ? 'or' : 'and';
}

function formatLocalDate(value: Date): string {
  var month = String(value.getMonth() + 1);
  var day = String(value.getDate());
  return String(value.getFullYear()) + '-' + (month.length < 2 ? '0' + month : month) + '-' + (day.length < 2 ? '0' + day : day);
}

function padTwoDigits(value: number): string {
  var text = String(value);
  return text.length < 2 ? '0' + text : text;
}

function applyDateFormatPattern(pattern: string, tokenValues: { [token: string]: string }): string {
  return pattern.replace(/YYYY|YY|MMMM|MMM|MM|M|DD|D|dddd|ddd|HH|H|hh|h|mm|ss|tt/g, function(token: string): string {
    return tokenValues[token] !== undefined ? tokenValues[token] : token;
  });
}

function applyTextCase(text: string, textCase: string): string {
  if (textCase === 'upper') { return text.toUpperCase(); }
  if (textCase === 'lower') { return text.toLowerCase(); }
  return text;
}

function toCssString(value: any): string {
  return String(value === undefined || value === null ? '' : value).trim();
}

function mergeStyleObjects(baseStyle: React.CSSProperties, overrideStyle: React.CSSProperties): React.CSSProperties {
  var merged: React.CSSProperties = {};
  var key: string;

  for (key in baseStyle) {
    if (Object.prototype.hasOwnProperty.call(baseStyle, key)) {
      (merged as any)[key] = (baseStyle as any)[key];
    }
  }

  for (key in overrideStyle) {
    if (Object.prototype.hasOwnProperty.call(overrideStyle, key)) {
      (merged as any)[key] = (overrideStyle as any)[key];
    }
  }

  return merged;
}

function toPriorityNumber(value: any, fallback: number): number {
  var parsed = parseInt(String(value === undefined || value === null ? '' : value), 10);
  if (isNaN(parsed)) {
    return fallback;
  }

  return parsed;
}

var CONDITIONAL_STYLE_REEVALUATION_INTERVAL_MS = 5 * 60 * 1000;

export class ListControl extends React.Component<IListControlProps, IListControlState> {
  private _refreshEventHandler: any;
  private _runtimeConfigEventHandler: any;
  private _fieldDisplayFormatMap: { [internalName: string]: number } = {};
  private _loadRowsRequestId: number = 0;
  private _libraryRefreshTimer: number = 0;
  private _libraryLoading: boolean = false;
  private _libraryRefreshPending: boolean = false;
  private _libraryTypeKey: string = '';
  private _libraryTypePromise: Promise<boolean>;
  private _libraryIsDocumentLibrary: boolean = false;
  private _filterReferenceTime: number = new Date().getTime();
  private _tableWrapEl: HTMLDivElement;
  private _tableHeadEl: HTMLTableSectionElement;
  private _stickyHeaderViewportEl: HTMLDivElement;
  private _stickyHeaderSourceHtml: string = '';
  private _stickyHeaderVisible: boolean = false;
  private _filterAnchorEl: HTMLElement;
  private _filterOptionsRequestId: number = 0;
  private _pagingEndpoint: string = '';
  private _pagingRequestBody: any = undefined;
  private _pagingRuntimeFilterFieldNames: string[] = [];
  private _scrollArrowResizeHandler: any;
  private _scrollArrowScrollHandler: any;
  private _lastReportedFilteredCount: number = -1;
  private _conditionalStyleReevaluationTimer: number = 0;

  public constructor(props: IListControlProps) {
    super(props);

    this.state = {
      selectedViewId: props.defaultViewId || this.getInitialViewId(props.views),
      fields: [],
      rows: [],
      loading: true,
      loadingMore: false,
      nextPageHref: '',
      error: null,
      selectedItemId: 0,
      selectedMode: 'view',
      navigationError: '',
      deleting: false,
      sortFieldName: '',
      sortDirection: '',
      activeFilterFieldName: '',
      filterPopoverStyle: {},
      activeFilterIsDate: false,
      activeFilterIsMultiSelect: false,
      activeFilterCompareDateOnly: true,
      activeFilterFieldType: '',
      activeFilterOptions: [],
      activeFilterOptionsLoading: false,
      activeFilterOptionsError: '',
      draftFilterOperator: 'contains',
      draftFilterValue: '',
      draftFilterValues: [],
      draftFilterEndValue: '',
      datePickerTarget: '',
      datePickerMonth: '',
      columnFilters: {},
      currentPage: 0,
      collapsedGroupKeys: {},
      displayFormUrl: '',
      displayFormLoading: false,
      displayFormError: '',
      embeddedByReportForms: false,
      runtimeFilterJson: '',
      runtimeConfigOwner: '',
      attachmentCountsByItemId: {},
      showScrollArrows: false,
      scrollArrowTop: 0,
      scrollArrowLeft: 0,
      scrollArrowRight: 0,
      attachmentDialogOpen: false,
      attachmentDialogFiles: [],
      attachmentDialogLoading: false,
      attachmentDialogError: '',
      attachmentPreviewUrl: '',
      attachmentPreviewName: '',
    };

    this._refreshEventHandler = this.handleExternalRefresh.bind(this);
    this._runtimeConfigEventHandler = this.handleRuntimeConfig.bind(this);
    this._scrollArrowResizeHandler = this.refreshTableViewport.bind(this);
    this._scrollArrowScrollHandler = this.refreshTableViewport.bind(this);
  }

  public componentDidMount(): void {
    this.logDiagnostic('Component mounted. listName=' + String(this.props.listName || '(none)') + ', defaultViewId=' + String(this.props.defaultViewId || '(none)'));
    if (typeof window !== 'undefined' && window.addEventListener) {
      window.addEventListener(LIST_CONTROL_REFRESH_EVENT, this._refreshEventHandler);
      window.addEventListener(LIST_CONTROL_RUNTIME_CONFIG_EVENT, this._runtimeConfigEventHandler);
      window.addEventListener('resize', this._scrollArrowResizeHandler);
      window.addEventListener('scroll', this._scrollArrowScrollHandler, true);
      var requestEvent: any;
      var requestDetail = { instanceId: String(this.props.context && this.props.context.instanceId || '').toLowerCase() };
      if (typeof (window as any).CustomEvent === 'function') {
        requestEvent = new (window as any).CustomEvent(LIST_CONTROL_RUNTIME_CONFIG_REQUEST_EVENT, { detail: requestDetail });
      } else {
        requestEvent = document.createEvent('CustomEvent');
        requestEvent.initCustomEvent(LIST_CONTROL_RUNTIME_CONFIG_REQUEST_EVENT, false, false, requestDetail);
      }
      window.dispatchEvent(requestEvent);
    }
    this.loadRows();
    this.updateLibraryRefreshTimer();
    this.updateConditionalStyleReevaluationTimer();
    this.reportFilteredCount();
  }

  public componentWillUnmount(): void {
    this._loadRowsRequestId += 1;
    this._libraryTypeKey = '';
    this._libraryTypePromise = undefined;
    this._libraryRefreshPending = false;
    if (this._libraryRefreshTimer) { window.clearInterval(this._libraryRefreshTimer); }
    this.clearConditionalStyleReevaluationTimer();
    if (typeof window !== 'undefined' && window.removeEventListener) {
      window.removeEventListener(LIST_CONTROL_REFRESH_EVENT, this._refreshEventHandler);
      window.removeEventListener(LIST_CONTROL_RUNTIME_CONFIG_EVENT, this._runtimeConfigEventHandler);
      window.removeEventListener('resize', this._scrollArrowResizeHandler);
      window.removeEventListener('scroll', this._scrollArrowScrollHandler, true);
    }
  }

  private updateConditionalStyleReevaluationTimer(): void {
    var hasConditionalStyles = !!String(this.props.conditionalStyleJson || '').trim();
    if (!hasConditionalStyles || typeof window === 'undefined') {
      this.clearConditionalStyleReevaluationTimer();
      return;
    }
    if (this._conditionalStyleReevaluationTimer) {
      return;
    }
    this._conditionalStyleReevaluationTimer = window.setInterval(() => {
      this.forceUpdate();
    }, CONDITIONAL_STYLE_REEVALUATION_INTERVAL_MS);
  }

  private clearConditionalStyleReevaluationTimer(): void {
    if (!this._conditionalStyleReevaluationTimer || typeof window === 'undefined') {
      return;
    }
    window.clearInterval(this._conditionalStyleReevaluationTimer);
    this._conditionalStyleReevaluationTimer = 0;
  }

  private openItemLinkDialog(itemLinkUrl: string): void {
    if (!itemLinkUrl) {
      return;
    }
    this.setState({
      displayFormUrl: appendQueryParam(itemLinkUrl, 'IsDlg', '1'),
      displayFormLoading: false,
      displayFormError: ''
    });
  }

  private openItemLinkWindow(itemLinkUrl: string): void {
    var width = 1100;
    var height = 800;
    var left = typeof window !== 'undefined' ? Math.max(0, Math.round((window.screen.availWidth - width) / 2)) : 0;
    var top = typeof window !== 'undefined' ? Math.max(0, Math.round((window.screen.availHeight - height) / 2)) : 0;
    var openedWindow = window.open(itemLinkUrl, '_blank', 'noopener,noreferrer,resizable=yes,scrollbars=yes,width=' + width + ',height=' + height + ',left=' + left + ',top=' + top);
    if (openedWindow) { openedWindow.opener = null; }
  }

  private closeDefaultDisplayForm(): void {
    this.setState({ displayFormUrl: '', displayFormLoading: false, displayFormError: '' }, () => this.loadRows());
  }

  private setDisplayFormFrameRef = (frame: HTMLIFrameElement): void => {
    if (!frame) {
      return;
    }
    var dialogFrame: any = frame;
    dialogFrame.cancelPopUp = () => this.closeDefaultDisplayForm();
    dialogFrame.commitPopup = () => this.closeDefaultDisplayForm();
    dialogFrame.commonModalDialogClose = () => this.closeDefaultDisplayForm();
  }

  public componentDidUpdate(prevProps: IListControlProps, prevState: IListControlState): void {
    if (prevProps.matchingDocumentFolders !== this.props.matchingDocumentFolders
      || prevProps.libraryLoadingMode !== this.props.libraryLoadingMode) {
      this.updateLibraryRefreshTimer();
      this._loadRowsRequestId += 1;
      this.setState({ libraryFolder: '', libraryFolderLoaded: '', libraryFolderScoped: undefined,
        libraryDocuments: [], libraryFolders: [], rows: [], loading: true, currentPage: 0 }, () => this.loadRows());
      return;
    }
    if (this.isLibraryBrowsing() && (prevProps.filterJson !== this.props.filterJson
      || prevProps.externalFilterJson !== this.props.externalFilterJson
      || prevState.columnFilters !== this.state.columnFilters || prevState.runtimeFilterJson !== this.state.runtimeFilterJson)) {
      this._loadRowsRequestId += 1;
      this.setState({ libraryFolder: '', currentPage: 0 }, () => this.loadRows());
      return;
    }
    if (prevProps.navigationTargetInstanceId !== this.props.navigationTargetInstanceId && this.state.navigationError) {
      this.setState({ navigationError: '' });
    }
    if (prevProps.conditionalStyleJson !== this.props.conditionalStyleJson) {
      this.updateConditionalStyleReevaluationTimer();
    }
    if (prevProps.isEditMode !== this.props.isEditMode) { this.updateLibraryRefreshTimer(); }
    if (this.isLibraryBrowsing() && prevState.deleting && !this.state.deleting && this._libraryRefreshPending) {
      this.loadRows();
    }
    if (this.isLibraryBrowsing() && prevProps.listName !== this.props.listName) {
      this._loadRowsRequestId += 1;
      this.setState({ libraryRoot: '', libraryFolder: '', libraryFolders: [], libraryDocuments: [], rows: [], fields: [] });
    }
    if (prevProps.listName !== this.props.listName || prevProps.defaultViewId !== this.props.defaultViewId) {
      if (this.isLibraryBrowsing()) { this._loadRowsRequestId += 1; }
      this.logDiagnostic('Props changed; resetting selection and reloading rows. listName=' + String(this.props.listName || '(none)') + ', viewId=' + String(this.props.defaultViewId || '(none)'));
      var nextSelectedViewId = this.props.defaultViewId || this.getInitialViewId(this.props.views);
      var selectedViewWillChange = nextSelectedViewId !== this.state.selectedViewId;
      this.setState({
        selectedViewId: nextSelectedViewId,
        libraryFolder: '',
        selectedItemId: 0,
        selectedMode: 'view',
        sortFieldName: '',
        sortDirection: '',
        activeFilterFieldName: '',
        draftFilterOperator: 'contains',
        draftFilterValue: '',
        columnFilters: {},
        currentPage: 0,
        collapsedGroupKeys: {},
      }, () => {
        this.props.onSelectionChange(0, 'view');
        if (!selectedViewWillChange) {
          this.loadRows();
        }
      });
      return;
    }

    if (prevProps.viewColumns !== this.props.viewColumns || prevProps.groupingJson !== this.props.groupingJson) {
      if (this.isLibraryBrowsing()) { this._loadRowsRequestId += 1; }
      this.setState({ currentPage: 0 }, () => this.loadRows());
      return;
    }

    if (prevState.selectedViewId !== this.state.selectedViewId) {
      if (this.isLibraryBrowsing()) {
        this._loadRowsRequestId += 1;
        this.setState({ libraryFolder: '', currentPage: 0, sortFieldName: '', sortDirection: '', collapsedGroupKeys: {} },
          () => this.loadRows());
      } else {
        if (this.state.currentPage !== 0) { this.setState({ currentPage: 0 }); }
        this.loadRows();
      }
      return;
    }

    if (prevProps.filterJson !== this.props.filterJson) {
      this._loadRowsRequestId += 1;
      this.setState({ currentPage: 0 }, () => this.loadRows());
      return;
    }
    if (prevProps.pageSize !== this.props.pageSize) {
      this.setState({ currentPage: 0 });
    }
    if (prevProps.fetchBatchSize !== this.props.fetchBatchSize || prevProps.isEditMode !== this.props.isEditMode) {
      this.loadRows();
      return;
    }
    var wasExternalServerSearch = this.isExternalServerSearch(
      prevProps.externalFilterJson, prevProps.externalSearchExecutionMode);
    var isExternalServerSearch = this.isExternalServerSearch(
      this.props.externalFilterJson, this.props.externalSearchExecutionMode);
    if ((prevProps.externalFilterJson !== this.props.externalFilterJson
      || prevProps.externalSearchExecutionMode !== this.props.externalSearchExecutionMode)
      && (wasExternalServerSearch || isExternalServerSearch)) {
      this.setState({ currentPage: 0 }, () => this.loadRows());
      return;
    }
    if (prevState.runtimeFilterJson !== this.state.runtimeFilterJson) {
      this.loadRows();
      return;
    }

    if ((prevState.sortFieldName !== this.state.sortFieldName
      || prevState.sortDirection !== this.state.sortDirection
      || prevState.columnFilters !== this.state.columnFilters
      || prevState.runtimeFilterJson !== this.state.runtimeFilterJson
      || prevProps.externalFilterJson !== this.props.externalFilterJson
      || prevProps.filterJson !== this.props.filterJson) && this.state.nextPageHref && !this.props.isEditMode
      && !isExternalServerSearch) {
      this.loadAllRemainingRows();
    }

    if (typeof window !== 'undefined') {
      this._stickyHeaderSourceHtml = '';
      window.setTimeout(() => this.refreshTableViewport(), 0);
    }
    this.reportFilteredCount(prevProps.externalFilterJson !== this.props.externalFilterJson
      || prevProps.externalSearchExecutionMode !== this.props.externalSearchExecutionMode);
  }

  private reportFilteredCount(force?: boolean): void {
    var count = this.getProcessedRows().length;
    if (force !== true && count === this._lastReportedFilteredCount) {
      return;
    }
    this._lastReportedFilteredCount = count;
    this.props.onFilteredCountChange(count);
  }

  private _setTableWrapRef = (el: HTMLDivElement): void => {
    this._tableWrapEl = el;
    this.refreshTableViewport();
  }

  private _setTableHeadRef = (el: HTMLTableSectionElement): void => {
    this._tableHeadEl = el;
    this.updateStickyHeaderPosition();
  }

  private _setStickyHeaderViewportRef = (el: HTMLDivElement): void => {
    this._stickyHeaderViewportEl = el;
    if (el) {
      el.onclick = this.handleStickyHeaderClick;
    }
    this.updateStickyHeaderPosition();
  }

  private handleStickyHeaderClick = (event: MouseEvent): void => {
    if (!this._stickyHeaderViewportEl || !this._tableHeadEl) { return; }
    var target = event.target as HTMLElement;
    while (target && target !== this._stickyHeaderViewportEl && !target.getAttribute('data-lc-sticky-index')) {
      target = target.parentElement;
    }
    if (!target || target === this._stickyHeaderViewportEl) { return; }
    event.preventDefault();
    event.stopPropagation();
    var sourceControls = this.getStickyHeaderControls(this._tableHeadEl);
    var sourceIndex = parseInt(String(target.getAttribute('data-lc-sticky-index') || ''), 10);
    var sourceControl = sourceControls[sourceIndex] as HTMLElement;
    if (!sourceControl) { return; }
    var isFilterButton = (' ' + String(target.className || '') + ' ').indexOf(' lc-header-action ') >= 0;
    if (isFilterButton) {
      this._filterAnchorEl = target;
    }
    (sourceControl as any).click();
    if (isFilterButton && typeof window !== 'undefined') {
      this._filterAnchorEl = target;
      window.setTimeout(() => this.updateActiveFilterPosition(), 0);
    }
  }

  private getStickyHeaderControls(root: Element): Element[] {
    var controls = root.querySelectorAll('button,input');
    var result: Element[] = [];
    for (var index = 0; index < controls.length; index += 1) {
      var control = controls[index] as HTMLElement;
      var ancestor = control.parentElement;
      var insideFilter = false;
      while (ancestor && ancestor !== root) {
        if ((' ' + String(ancestor.className || '') + ' ').indexOf(' lc-filter-popover ') >= 0) {
          insideFilter = true;
          break;
        }
        ancestor = ancestor.parentElement;
      }
      if (!insideFilter) {
        result.push(control);
      }
    }
    return result;
  }

  private refreshTableViewport(): void {
    this.refreshScrollArrows();
    this.updateStickyHeaderPosition();
    this.updateActiveFilterPosition();
  }

  private refreshScrollArrows(): void {
    this.updateScrollArrowVisibility();
    this.updateScrollArrowPosition();
  }

  private updateScrollArrowVisibility(): void {
    if (!this._tableWrapEl) {
      return;
    }

    var overflowing = this._tableWrapEl.scrollWidth > this._tableWrapEl.clientWidth + 1;
    if (overflowing !== this.state.showScrollArrows) {
      this.setState({ showScrollArrows: overflowing });
    }
  }

  // Positions the arrows via fixed coordinates centered on the currently visible slice of the
  // table (intersection of its bounding rect with the viewport), so they stay reachable in the
  // middle of the view regardless of vertical scroll position instead of drifting to the bottom.
  private updateScrollArrowPosition(): void {
    if (!this._tableWrapEl || typeof window === 'undefined') {
      return;
    }

    var viewportHeight = window.innerHeight || document.documentElement.clientHeight || 0;
    var viewportWidth = window.innerWidth || document.documentElement.clientWidth || 0;
    var rect = this._tableWrapEl.getBoundingClientRect();
    var visibleTop = Math.max(rect.top, 0);
    var visibleBottom = Math.min(rect.bottom, viewportHeight);
    var centerY = Math.round((visibleTop + visibleBottom) / 2);
    var leftPx = Math.round(rect.left);
    var rightPx = Math.round(viewportWidth - rect.right);

    if (centerY !== this.state.scrollArrowTop || leftPx !== this.state.scrollArrowLeft || rightPx !== this.state.scrollArrowRight) {
      this.setState({ scrollArrowTop: centerY, scrollArrowLeft: leftPx, scrollArrowRight: rightPx });
    }
  }

  private updateStickyHeaderPosition(): void {
    if (!this._tableWrapEl || !this._tableHeadEl || !this._stickyHeaderViewportEl) { return; }
    var wrapRect = this._tableWrapEl.getBoundingClientRect();
    var headerHeight = this._tableHeadEl.getBoundingClientRect().height;
    var stickyTop = this.getStickyViewportTop(wrapRect);
    var shouldStick = wrapRect.top < stickyTop && wrapRect.bottom > stickyTop + headerHeight;
    if (shouldStick !== this._stickyHeaderVisible) {
      this._stickyHeaderVisible = shouldStick;
      this.logDiagnostic('Sticky header ' + (shouldStick ? 'shown' : 'hidden')
        + '. tableTop=' + String(Math.round(wrapRect.top))
        + ', tableBottom=' + String(Math.round(wrapRect.bottom))
        + ', stickyTop=' + String(Math.round(stickyTop))
        + ', headerHeight=' + String(Math.round(headerHeight)));
    }
    if (!shouldStick) {
      this._stickyHeaderViewportEl.style.display = 'none';
      return;
    }

    var sourceHtml = this._tableHeadEl.innerHTML;
    if (sourceHtml !== this._stickyHeaderSourceHtml || this._stickyHeaderViewportEl.children.length === 0) {
      var activeStickyIndex = this._filterAnchorEl && this._stickyHeaderViewportEl.contains(this._filterAnchorEl)
        ? parseInt(String(this._filterAnchorEl.getAttribute('data-lc-sticky-index') || ''), 10) : -1;
      this._stickyHeaderViewportEl.innerHTML = '';
      var stickyTable = document.createElement('table');
      stickyTable.className = 'lc-table lc-sticky-header-table';
      var stickyHead = this._tableHeadEl.cloneNode(true) as HTMLTableSectionElement;
      var filterPopovers = stickyHead.querySelectorAll('.lc-filter-popover');
      for (var popoverIndex = 0; popoverIndex < filterPopovers.length; popoverIndex += 1) {
        var popover = filterPopovers[popoverIndex];
        if (popover.parentElement) {
          popover.parentElement.removeChild(popover);
        }
      }
      var stickyControls = this.getStickyHeaderControls(stickyHead);
      for (var controlIndex = 0; controlIndex < stickyControls.length; controlIndex += 1) {
        stickyControls[controlIndex].setAttribute('data-lc-sticky-index', String(controlIndex));
      }
      if (this.state.activeFilterFieldName && activeStickyIndex >= 0 && activeStickyIndex < stickyControls.length) {
        this._filterAnchorEl = stickyControls[activeStickyIndex] as HTMLElement;
      }
      var stickyColGroup = document.createElement('colgroup');
      var stickyHeaderCells = stickyHead.children.length > 0 ? stickyHead.children[0].children : [];
      for (var colIndex = 0; colIndex < stickyHeaderCells.length; colIndex += 1) {
        stickyColGroup.appendChild(document.createElement('col'));
      }
      stickyTable.appendChild(stickyColGroup);
      stickyTable.appendChild(stickyHead);
      this._stickyHeaderViewportEl.appendChild(stickyTable);
      this._stickyHeaderSourceHtml = sourceHtml;
    }

    var tableElement = this._tableHeadEl.parentElement as HTMLElement;
    var clonedTable = this._stickyHeaderViewportEl.children[0] as HTMLElement;
    var sourceCells = this._tableHeadEl.children.length > 0 ? this._tableHeadEl.children[0].children : [];
    var clonedColGroup = clonedTable.children[0] as HTMLElement;
    var clonedHead = clonedTable.children[1] as HTMLElement;
    var clonedCells = clonedHead && clonedHead.children.length > 0 ? clonedHead.children[0].children : [];
    var clonedColumns = clonedColGroup ? clonedColGroup.children : [];
    var totalTableWidth = 0;
    for (var cellIndex = 0; cellIndex < sourceCells.length && cellIndex < clonedCells.length; cellIndex += 1) {
      var measuredCellWidth = (sourceCells[cellIndex] as HTMLElement).getBoundingClientRect().width;
      var cellWidth = measuredCellWidth.toFixed(2) + 'px';
      var clonedCell = clonedCells[cellIndex] as HTMLElement;
      clonedCell.style.width = '';
      clonedCell.style.minWidth = '';
      clonedCell.style.maxWidth = '';
      if (cellIndex < clonedColumns.length) {
        (clonedColumns[cellIndex] as HTMLElement).style.width = cellWidth;
      }
      totalTableWidth += measuredCellWidth;
    }
    clonedTable.style.width = totalTableWidth.toFixed(2) + 'px';
    clonedTable.style.left = Math.round(-this._tableWrapEl.scrollLeft) + 'px';
    this._stickyHeaderViewportEl.style.display = 'block';
    this._stickyHeaderViewportEl.style.top = Math.round(stickyTop) + 'px';
    this._stickyHeaderViewportEl.style.left = Math.round(wrapRect.left + this._tableWrapEl.clientLeft) + 'px';
    this._stickyHeaderViewportEl.style.width = Math.round(this._tableWrapEl.clientWidth) + 'px';
    this._stickyHeaderViewportEl.style.height = Math.round(headerHeight) + 'px';
  }

  private getStickyViewportTop(wrapRect: ClientRect): number {
    if (typeof document === 'undefined' || typeof window === 'undefined' || !document.elementFromPoint) { return 0; }
    var viewportHeight = window.innerHeight || document.documentElement.clientHeight || 0;
    var probeX = Math.max(1, Math.min((window.innerWidth || document.documentElement.clientWidth || 0) - 1, Math.round((wrapRect.left + wrapRect.right) / 2)));
    var stickyTop = this.getScrollViewportTop(viewportHeight);
    for (var probeCount = 0; probeCount < 6 && stickyTop < Math.min(240, viewportHeight); probeCount += 1) {
      var probeY = Math.max(1, stickyTop + 1);
      var element: HTMLElement = document.elementFromPoint(probeX, probeY) as HTMLElement;
      var chromeElement: HTMLElement | undefined = undefined;
      while (element && element !== document.body) {
        var position = window.getComputedStyle(element).position;
        var elementRect = element.getBoundingClientRect();
        if (element !== this._stickyHeaderViewportEl && (position === 'fixed' || position === 'sticky') && elementRect.top <= probeY && elementRect.bottom > probeY) {
          chromeElement = element;
        }
        element = element.parentElement;
      }
      if (!chromeElement) { break; }
      var chromeBottom = Math.round(chromeElement.getBoundingClientRect().bottom);
      if (chromeBottom <= stickyTop) { break; }
      stickyTop = chromeBottom;
    }
    return stickyTop;
  }

  private getScrollViewportTop(viewportHeight: number): number {
    if (!this._tableWrapEl || typeof window === 'undefined') { return 0; }
    var stickyTop = 0;
    var ancestor = this._tableWrapEl.parentElement;
    while (ancestor && ancestor !== document.body && ancestor !== document.documentElement) {
      var computedStyle = window.getComputedStyle(ancestor);
      var overflowY = String(computedStyle.overflowY || '').toLowerCase();
      var canScrollVertically = (overflowY === 'auto' || overflowY === 'scroll' || overflowY === 'overlay')
        && ancestor.scrollHeight > ancestor.clientHeight + 1;
      if (canScrollVertically) {
        var ancestorRect = ancestor.getBoundingClientRect();
        if (ancestorRect.bottom > 0 && ancestorRect.top < viewportHeight) {
          stickyTop = Math.max(stickyTop, Math.max(0, Math.round(ancestorRect.top)));
        }
      }
      ancestor = ancestor.parentElement;
    }
    return stickyTop;
  }

  private scrollTableHorizontally(direction: number): void {
    if (!this._tableWrapEl) {
      return;
    }

    var amount = Math.max(120, Math.round(this._tableWrapEl.clientWidth * 0.6));
    var nextLeft = this._tableWrapEl.scrollLeft + (amount * direction);
    if (this._tableWrapEl.scrollTo) {
      this._tableWrapEl.scrollTo({ left: nextLeft, behavior: 'smooth' });
    } else {
      this._tableWrapEl.scrollLeft = nextLeft;
    }
  }

  private getInitialViewId(views: IListControlViewOption[]): string {
    for (var i = 0; i < views.length; i += 1) {
      if (views[i].isDefault) {
        return String(views[i].key);
      }
    }
    return views.length > 0 ? String(views[0].key) : '';
  }

  private getSelectedViewLabel(): string {
    var views = this.props.views || [];
    for (var i = 0; i < views.length; i += 1) {
      if (String(views[i].key) === String(this.state.selectedViewId)) {
        return views[i].text;
      }
    }
    return '';
  }

  private handleExternalRefresh(event: any): void {
    var detail = event && event.detail ? event.detail : {};
    var sourceListName = String(detail.listName || '');
    if (!sourceListName || !this.props.listName) {
      return;
    }

    if (sourceListName.toLowerCase() !== String(this.props.listName).toLowerCase()) {
      return;
    }

    this.logDiagnostic('Received external refresh event for list: ' + sourceListName);
    this.loadRows();
  }

  private handleRuntimeConfig(event: any): void {
    var detail = event && event.detail ? event.detail : {};
    var targetInstanceId = String(detail.instanceId || '').toLowerCase();
    var currentInstanceId = String(this.props.context && this.props.context.instanceId || '').toLowerCase();
    if (!targetInstanceId || targetInstanceId !== currentInstanceId) {
      return;
    }

    var owner = String(detail.owner || '');
    if (detail.active === false) {
      if (this.state.runtimeConfigOwner && owner && this.state.runtimeConfigOwner !== owner) {
        return;
      }
      this.setState({ embeddedByReportForms: false, runtimeFilterJson: '', runtimeConfigOwner: '' });
      return;
    }

    this.setState({
      embeddedByReportForms: true,
      runtimeFilterJson: String(detail.filterJson || ''),
      runtimeConfigOwner: owner
    });
  }

  private getWebUrl(): string {
    return this.props.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
  }

  private async getJsonWithFallback(url: string): Promise<any> {
    this.logDiagnostic('REST request: GET ' + url);
    var response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
      cache: 'no-store',
      headers: {
        'Cache-Control': 'no-cache, no-store',
        Pragma: 'no-cache'
      }
    });
    this.logDiagnostic('REST response: GET ' + url + ' -> HTTP ' + String(response.status) + ' ' + response.statusText);
    if (!response.ok && response.status !== 406 && response.status !== 415) { return response; }

    if (!response.ok) {
      this.logDiagnostic('REST retry (verbose): GET ' + url);
      response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
        cache: 'no-store',
        headers: {
          Accept: 'application/json;odata=verbose',
          'OData-Version': '3.0',
          'Cache-Control': 'no-cache, no-store',
          Pragma: 'no-cache'
        }
      });
      this.logDiagnostic('REST response (verbose): GET ' + url + ' -> HTTP '
        + String(response.status) + ' ' + response.statusText);
      if (!response.ok && response.status !== 406 && response.status !== 415) { return response; }
    }

    if (!response.ok) {
      this.logDiagnostic('REST retry (minimalmetadata): GET ' + url);
      response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
        cache: 'no-store',
        headers: {
          Accept: 'application/json;odata=minimalmetadata',
          'Cache-Control': 'no-cache, no-store',
          Pragma: 'no-cache'
        }
      });
      this.logDiagnostic('REST response (minimalmetadata): GET ' + url + ' -> HTTP '
        + String(response.status) + ' ' + response.statusText);
      if (!response.ok && response.status !== 406 && response.status !== 415) { return response; }
    }

    if (!response.ok) {
      this.logDiagnostic('REST retry (nometadata): GET ' + url);
      response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1, {
        cache: 'no-store',
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Cache-Control': 'no-cache, no-store',
          Pragma: 'no-cache'
        }
      });
      this.logDiagnostic('REST response (nometadata): GET ' + url + ' -> HTTP '
        + String(response.status) + ' ' + response.statusText);
    }

    return response;
  }

  private async postJsonWithFallback(url: string, body: any): Promise<any> {
    var payload = JSON.stringify(body || {});
    this.logDiagnostic('REST request: POST ' + url + ' payloadKeys=' + Object.keys(body || {}).join(','));
    var response = await this.props.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
      headers: {
        'Content-Type': 'application/json; charset=utf-8'
      },
      body: payload
    });
    this.logDiagnostic('REST response: POST ' + url + ' -> HTTP ' + String(response.status) + ' ' + response.statusText);
    if (!response.ok && response.status !== 406 && response.status !== 415) { return response; }

    if (!response.ok) {
      this.logDiagnostic('REST retry (verbose): POST ' + url);
      response = await this.props.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
        headers: {
          Accept: 'application/json;odata=verbose',
          'Content-Type': 'application/json;odata=verbose',
          'OData-Version': '3.0'
        },
        body: payload
      });
      this.logDiagnostic('REST response (verbose): POST ' + url + ' -> HTTP '
        + String(response.status) + ' ' + response.statusText);
      if (!response.ok && response.status !== 406 && response.status !== 415) { return response; }
    }

    if (!response.ok) {
      this.logDiagnostic('REST retry (minimalmetadata): POST ' + url);
      response = await this.props.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
        headers: {
          Accept: 'application/json;odata=minimalmetadata',
          'Content-Type': 'application/json;odata=minimalmetadata'
        },
        body: payload
      });
      this.logDiagnostic('REST response (minimalmetadata): POST ' + url + ' -> HTTP '
        + String(response.status) + ' ' + response.statusText);
      if (!response.ok && response.status !== 406 && response.status !== 415) { return response; }
    }

    if (!response.ok) {
      this.logDiagnostic('REST retry (nometadata): POST ' + url);
      response = await this.props.context.spHttpClient.post(url, SPHttpClient.configurations.v1, {
        headers: {
          Accept: 'application/json;odata=nometadata',
          'Content-Type': 'application/json;odata=nometadata'
        },
        body: payload
      });
      this.logDiagnostic('REST response (nometadata): POST ' + url + ' -> HTTP '
        + String(response.status) + ' ' + response.statusText);
    }

    return response;
  }

  private buildViewIdCandidates(selectedViewId: string): string[] {
    var normalized = trimGuidBraces(selectedViewId);
    var candidates = [String(selectedViewId || ''), normalized, '{' + normalized + '}'];
    var unique: string[] = [];

    for (var i = 0; i < candidates.length; i += 1) {
      var value = String(candidates[i] || '');
      if (value && unique.indexOf(value) < 0) {
        unique.push(value);
      }
    }

    return unique;
  }

  private buildMinimalViewXml(viewQuery: string, viewFieldNames: string[], rowLimit: number, scope: any): string {
    var queryText = String(viewQuery || '').trim();
    var queryDocument = new DOMParser().parseFromString(
      /^<Query(?:\s|>)/i.test(queryText) ? queryText : '<Query>' + queryText + '</Query>',
      'text/xml'
    );
    if (queryDocument.getElementsByTagName('parsererror').length > 0 || queryDocument.getElementsByTagName('Query').length === 0) {
      throw new Error('The selected SharePoint view query is invalid.');
    }

    var xmlDocument = new DOMParser().parseFromString('<View><Query/><ViewFields/></View>', 'text/xml');
    var viewElement = xmlDocument.getElementsByTagName('View')[0];
    var existingQuery = xmlDocument.getElementsByTagName('Query')[0];
    var queryElement = xmlDocument.importNode(queryDocument.getElementsByTagName('Query')[0], true);
    viewElement.replaceChild(queryElement, existingQuery);
    // The List renders Designer groups from item rows, not SharePoint group summaries.
    ['GroupBy', 'Aggregations'].forEach(function(tag: string): void {
      var nodes = viewElement.getElementsByTagName(tag);
      while (nodes.length) { nodes[0].parentNode.removeChild(nodes[0]); }
    });

    var viewFieldsElement = xmlDocument.getElementsByTagName('ViewFields')[0];
    for (var fieldIndex = 0; fieldIndex < viewFieldNames.length; fieldIndex += 1) {
      var fieldName = String(viewFieldNames[fieldIndex] || '');
      if (fieldName) {
        var fieldRef = xmlDocument.createElement('FieldRef');
        fieldRef.setAttribute('Name', fieldName);
        viewFieldsElement.appendChild(fieldRef);
      }
    }

    var normalizedScope = String(scope === undefined || scope === null ? '' : scope).toLowerCase();
    var scopeNames: { [key: string]: string } = {
      '1': 'Recursive',
      '2': 'RecursiveAll',
      '3': 'FilesOnly',
      'recursive': 'Recursive',
      'recursiveall': 'RecursiveAll',
      'filesonly': 'FilesOnly'
    };
    if (scopeNames[normalizedScope]) {
      viewElement.setAttribute('Scope', scopeNames[normalizedScope]);
    }

    if (rowLimit > 0) {
      var rowLimitElement = xmlDocument.createElement('RowLimit');
      rowLimitElement.setAttribute('Paged', 'TRUE');
      rowLimitElement.appendChild(xmlDocument.createTextNode(String(rowLimit)));
      viewElement.appendChild(rowLimitElement);
    }

    return new XMLSerializer().serializeToString(xmlDocument);
  }

  private addFieldsToViewXml(viewXml: string, fieldNames: string[]): string {
    if (!viewXml || fieldNames.length === 0) {
      return viewXml;
    }
    var xmlDocument = new DOMParser().parseFromString(viewXml, 'text/xml');
    var viewElement = xmlDocument.getElementsByTagName('View')[0];
    if (!viewElement || xmlDocument.getElementsByTagName('parsererror').length > 0) {
      return viewXml;
    }
    var viewFieldsElements = viewElement.getElementsByTagName('ViewFields');
    var viewFieldsElement = viewFieldsElements.length > 0 ? viewFieldsElements[0] : xmlDocument.createElement('ViewFields');
    if (viewFieldsElements.length === 0) {
      viewElement.appendChild(viewFieldsElement);
    }
    var existingFields: { [fieldName: string]: boolean } = {};
    var fieldRefs = viewFieldsElement.getElementsByTagName('FieldRef');
    for (var i = 0; i < fieldRefs.length; i += 1) {
      existingFields[String(fieldRefs[i].getAttribute('Name') || '').toLowerCase()] = true;
    }
    for (var j = 0; j < fieldNames.length; j += 1) {
      var fieldName = String(fieldNames[j] || '').trim();
      if (!fieldName || existingFields[fieldName.toLowerCase()]) { continue; }
      var fieldRef = xmlDocument.createElement('FieldRef');
      fieldRef.setAttribute('Name', fieldName);
      viewFieldsElement.appendChild(fieldRef);
      existingFields[fieldName.toLowerCase()] = true;
    }
    return new XMLSerializer().serializeToString(xmlDocument);
  }

  private isExternalServerSearch(filterJson?: string, executionMode?: string): boolean {
    return executionMode === 'server' && !!String(filterJson || '').trim();
  }

  private getCamlValueType(fieldType: string): string {
    var normalized = String(fieldType || '').toLowerCase();
    if (normalized.indexOf('datetime') >= 0) { return 'DateTime'; }
    if (normalized === 'boolean') { return 'Boolean'; }
    if (normalized === 'number' || normalized === 'currency' || normalized === 'integer'
      || normalized === 'counter') { return 'Number'; }
    if (normalized.indexOf('lookup') >= 0 || normalized.indexOf('user') >= 0) { return 'Integer'; }
    return 'Text';
  }

  private createCamlValueElement(xmlDocument: XMLDocument, condition: any, value: any): Element {
    var valueElement = xmlDocument.createElement('Value');
    var camlValueType = this.getCamlValueType(condition.fieldType);
    valueElement.setAttribute('Type', camlValueType);
    if (camlValueType === 'DateTime') {
      valueElement.setAttribute('IncludeTimeValue', condition.dateOnly === true ? 'FALSE' : 'TRUE');
    }
    var textValue = String(value === undefined || value === null ? '' : value);
    if (camlValueType === 'Boolean') {
      textValue = /^(true|yes|1)$/i.test(textValue) ? '1' : '0';
    }
    valueElement.appendChild(xmlDocument.createTextNode(textValue));
    return valueElement;
  }

  private createCamlLeafCondition(xmlDocument: XMLDocument, condition: any, value: any): Element {
    var operator = normalizeFilterOperator(condition.operator);
    if (operator === 'endswith' || operator === 'notcontains') {
      throw new Error('Server search does not support the '
        + (operator === 'endswith' ? 'Ends with' : 'Does not contain')
        + ' operator. Use Local search for this operator.');
    }
    var operatorNames: { [operator: string]: string } = {
      eq: 'Eq',
      ne: 'Neq',
      contains: 'Contains',
      startswith: 'BeginsWith',
      gt: 'Gt',
      ge: 'Geq',
      lt: 'Lt',
      le: 'Leq'
    };
    var comparison = xmlDocument.createElement(operatorNames[operator] || 'Contains');
    var fieldRef = xmlDocument.createElement('FieldRef');
    fieldRef.setAttribute('Name', String(condition.field || ''));
    var normalizedFieldType = String(condition.fieldType || '').toLowerCase();
    if (normalizedFieldType.indexOf('lookup') >= 0 || normalizedFieldType.indexOf('user') >= 0) {
      fieldRef.setAttribute('LookupId', 'TRUE');
    }
    comparison.appendChild(fieldRef);
    comparison.appendChild(this.createCamlValueElement(xmlDocument, condition, value));
    return comparison;
  }

  private combineCamlConditions(xmlDocument: XMLDocument, left: Element, right: Element, logical: string): Element {
    var combined = xmlDocument.createElement(String(logical || '').toLowerCase() === 'or' ? 'Or' : 'And');
    combined.appendChild(left);
    combined.appendChild(right);
    return combined;
  }

  private createCamlCondition(xmlDocument: XMLDocument, condition: any): Element {
    var fieldName = String(condition && condition.field || '').trim();
    if (!fieldName) {
      throw new Error('Server search received a condition without a field.');
    }
    if (String(condition.valueType || '').toLowerCase() === 'expression') {
      throw new Error('Server search does not support expression-based values.');
    }
    var values = Array.isArray(condition.value) ? condition.value : [condition.value];
    var filteredValues = values.filter(function(value: any): boolean {
      return value !== undefined && value !== null && String(value).trim() !== '';
    });
    if (filteredValues.length === 0) {
      throw new Error('Server search received an empty condition value for ' + fieldName + '.');
    }
    var aggregate = this.createCamlLeafCondition(xmlDocument, condition, filteredValues[0]);
    for (var valueIndex = 1; valueIndex < filteredValues.length; valueIndex += 1) {
      var valueLogical = normalizeFilterOperator(condition.operator) === 'ne' ? 'and' : 'or';
      aggregate = this.combineCamlConditions(xmlDocument, aggregate,
        this.createCamlLeafCondition(xmlDocument, condition, filteredValues[valueIndex]), valueLogical);
    }
    return aggregate;
  }

  private applyExternalServerSearchToViewXml(viewXml: string): string {
    var source = String(this.props.externalFilterJson || '').trim();
    var conditions: any[];
    try {
      conditions = JSON.parse(source);
    } catch (error) {
      throw new Error('Search Control server filter is invalid JSON: '
        + String(error && error.message ? error.message : error));
    }
    if (!Array.isArray(conditions) || conditions.length === 0) {
      throw new Error('Search Control server filter does not contain any conditions.');
    }

    var xmlDocument = new DOMParser().parseFromString(String(viewXml || '<View></View>'), 'text/xml');
    if (xmlDocument.getElementsByTagName('parsererror').length > 0) {
      throw new Error('The SharePoint view definition is invalid.');
    }
    var viewElement = xmlDocument.getElementsByTagName('View')[0];
    if (!viewElement) {
      throw new Error('The SharePoint view definition does not contain a View element.');
    }
    var queryElements = viewElement.getElementsByTagName('Query');
    var queryElement = queryElements.length > 0 ? queryElements[0] : xmlDocument.createElement('Query');
    if (queryElements.length === 0) {
      viewElement.insertBefore(queryElement, viewElement.firstChild);
    }
    var whereElements = queryElement.getElementsByTagName('Where');
    while (whereElements.length > 0) {
      whereElements[0].parentNode.removeChild(whereElements[0]);
    }

    var aggregate = this.createCamlCondition(xmlDocument, conditions[0]);
    for (var conditionIndex = 1; conditionIndex < conditions.length; conditionIndex += 1) {
      aggregate = this.combineCamlConditions(xmlDocument, aggregate,
        this.createCamlCondition(xmlDocument, conditions[conditionIndex]), conditions[conditionIndex].logical);
    }
    var whereElement = xmlDocument.createElement('Where');
    whereElement.appendChild(aggregate);
    queryElement.insertBefore(whereElement, queryElement.firstChild);
    return new XMLSerializer().serializeToString(xmlDocument);
  }

  private async loadSelectedViewXml(selectedViewId: string, viewFieldNames: string[]): Promise<string> {
    if (!selectedViewId) {
      return '';
    }

    var webUrl = this.getWebUrl();
    var listPath = "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName) + "')";
    var viewIds = this.buildViewIdCandidates(selectedViewId);
    var urls: string[] = [];

    for (var i = 0; i < viewIds.length; i += 1) {
      var encoded = encodeURIComponent(viewIds[i]);
      var normalized = encodeURIComponent(trimGuidBraces(viewIds[i]));
      urls.push(webUrl + listPath + "/views/getById('" + encoded + "')?$select=ViewQuery,RowLimit,Scope");
      urls.push(webUrl + listPath + "/views(guid'" + normalized + "')?$select=ViewQuery,RowLimit,Scope");
    }

    for (var j = 0; j < urls.length; j += 1) {
      try {
        var response = await this.getJsonWithFallback(urls[j]);
        if (!response.ok) {
          continue;
        }

        var data = await response.json();
        var viewData = data && data.d ? data.d : data;
        if (viewData && viewData.ViewQuery !== undefined && viewData.ViewQuery !== null) {
          var rowLimit = parseInt(String(viewData.RowLimit || ''), 10);
          var viewXml = this.buildMinimalViewXml(String(viewData.ViewQuery), viewFieldNames, isNaN(rowLimit) ? 0 : rowLimit, viewData.Scope);
          this.logDiagnostic('Loaded minimal selected view CAML. HasFilter=' + String(/<Where(?:\s|>)/i.test(viewXml)) + ', hasSort=' + String(/<OrderBy(?:\s|>)/i.test(viewXml)) + ', fields=' + String(viewFieldNames.length) + '.');
          return viewXml;
        }
      } catch (viewXmlError) {
        this.logDiagnostic('loadSelectedViewXml: Attempt failed for url=' + urls[j] + ': ' + (viewXmlError && viewXmlError.message ? viewXmlError.message : String(viewXmlError)));
      }
    }

    throw new Error('Failed to load the selected SharePoint view definition.');
  }

  private async loadSelectedViewFieldNames(selectedViewId: string): Promise<string[]> {
    if (!selectedViewId) {
      return [];
    }

    var webUrl = this.getWebUrl();
    var listPath = "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName) + "')";
    var viewIds = this.buildViewIdCandidates(selectedViewId);
    var urls: string[] = [];

    for (var i = 0; i < viewIds.length; i += 1) {
      var encoded = encodeURIComponent(viewIds[i]);
      var normalized = encodeURIComponent(trimGuidBraces(viewIds[i]));
      urls.push(webUrl + listPath + "/views/getById('" + encoded + "')/ViewFields");
      urls.push(webUrl + listPath + "/views(guid'" + normalized + "')/ViewFields");
    }

    for (var j = 0; j < urls.length; j += 1) {
      try {
        var response = await this.getJsonWithFallback(urls[j]);

        if (!response.ok) {
          continue;
        }

        var data = await response.json();
        var names = normalizeViewFieldNames(data.value);
        if (names.length === 0) {
          names = normalizeViewFieldNames(data.Items);
        }
        if (names.length === 0) {
          names = normalizeViewFieldNames(data && data.d && data.d.Items);
        }
        if (names.length > 0) {
          return names;
        }
      } catch (viewFieldsError) {
        this.logDiagnostic('loadSelectedViewFieldNames: Attempt failed for url=' + urls[j] + ': ' + (viewFieldsError && viewFieldsError.message ? viewFieldsError.message : String(viewFieldsError)));
      }
    }

    this.logDiagnostic('loadSelectedViewFieldNames: No view field names resolved for viewId=' + String(selectedViewId));
    return [];
  }

  private getDisplayFields(): IListFieldDefinition[] {
    var visibleStateFields = this.state.fields.filter(function(field: IListFieldDefinition) {
      return field.RuntimeFilterOnly !== true;
    });
    if (this.state.selectedViewId !== this.props.defaultViewId || !this.props.viewColumns || this.props.viewColumns.length === 0) {
      return this.ensureLibraryNameField(visibleStateFields);
    }

    var byName: { [fieldName: string]: IListFieldDefinition } = {};
    for (var i = 0; i < visibleStateFields.length; i += 1) {
      var field = visibleStateFields[i];
      var fieldName = String(field.RealFieldName || field.Name || '').toLowerCase();
      var responseName = String(field.Name || '').toLowerCase();
      if (fieldName) { byName[fieldName] = field; }
      if (responseName) { byName[responseName] = field; }
    }

    var configured: IListFieldDefinition[] = [];
    var addedFieldNames: { [name: string]: boolean } = {};
    for (var j = 0; j < this.props.viewColumns.length; j += 1) {
      var column = this.props.viewColumns[j];
      var columnKey = String(column.fieldName || '').toLowerCase();
      // Guard against a duplicate saved column (e.g. a SharePoint view listing the same field
      // twice) rendering the same value twice with no visible separator between cells.
      if (!columnKey || addedFieldNames[columnKey]) { continue; }
      var match = byName[columnKey];
      if (match) {
        addedFieldNames[columnKey] = true;
        configured.push(Object.assign({}, match, {
          DisplayName: column.displayName || match.DisplayName || match.Name,
          ConfiguredWidth: column.width || ''
        }));
      }
    }
    return this.ensureLibraryNameField(configured);
  }

  private ensureLibraryNameField(fields: IListFieldDefinition[]): IListFieldDefinition[] {
    var nameField: IListFieldDefinition = { Name: 'FileLeafRef', DisplayName: strings.RuntimeLibraryDocumentName, TypeAsString: 'File' };
    return this.isLibraryBrowsing() && !fields.some((field) => this.isTitleField(field))
      ? [nameField].concat(fields) : fields;
  }

  private getConfiguredColumnStyle(field: IListFieldDefinition): React.CSSProperties {
    var width = parseInt(String(field.ConfiguredWidth || ''), 10);
    if (!isNaN(width) && width > 0) {
      return { width: width + 'px', minWidth: width + 'px', maxWidth: width + 'px' };
    }
    return {};
  }

  private getFieldsForConsumption(rawFields: IListFieldDefinition[], viewFieldNames: string[]): IListFieldDefinition[] {
    if (viewFieldNames.length === 0) {
      return rawFields.filter(function(field: IListFieldDefinition) {
        return !(field.Hidden === true || field.Hidden === 'TRUE');
      });
    }

    var byName: { [name: string]: IListFieldDefinition } = {};
    for (var i = 0; i < rawFields.length; i += 1) {
      var field = rawFields[i];
      var key = String(field.Name || field.RealFieldName || '');
      var real = String(field.RealFieldName || '');
      if (key) {
        byName[key] = field;
      }
      if (real) {
        byName[real] = field;
      }
    }

    var mapped: IListFieldDefinition[] = [];
    for (var j = 0; j < viewFieldNames.length; j += 1) {
      var viewFieldName = String(viewFieldNames[j] || '');
      if (!viewFieldName) {
        continue;
      }

      var match = byName[viewFieldName];
      if (match) {
        mapped.push(match);
      } else if (!isSystemItemKey(viewFieldName)) {
        mapped.push({ Name: viewFieldName, DisplayName: viewFieldName });
      }
    }

    return mapped;
  }

  private async loadListFieldTypeMap(viewFieldNames: string[]): Promise<{ [internalName: string]: string }> {
    if (!viewFieldNames || viewFieldNames.length === 0) {
      return {};
    }

    try {
      var endpoint = this.getWebUrl() + "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName) + "')/fields?$select=InternalName,TypeAsString,DisplayFormat";
      var response = await this.getJsonWithFallback(endpoint);
      if (!response.ok) {
        return {};
      }

      var data = await response.json();
      var fields = toArray(data.value);
      if (fields.length === 0) {
        fields = toArray(data && data.d && data.d.results);
      }

      var requested: { [name: string]: boolean } = {};
      for (var i = 0; i < viewFieldNames.length; i += 1) {
        requested[String(viewFieldNames[i] || '')] = true;
      }

      var map: { [internalName: string]: string } = {};
      for (var j = 0; j < fields.length; j += 1) {
        var field = fields[j] || {};
        var internalName = String(field.InternalName || '');
        if (!internalName || !requested[internalName]) {
          continue;
        }
        map[internalName] = String(field.TypeAsString || '');
        map[internalName.toLowerCase()] = String(field.TypeAsString || '');
        if (String(field.TypeAsString || '').toLowerCase() === 'datetime') {
          var displayFormat = parseInt(String(field.DisplayFormat), 10);
          this._fieldDisplayFormatMap[internalName.toLowerCase()] = isNaN(displayFormat) ? 1 : displayFormat;
        }
      }

      return map;
    } catch (error) {
      this.logDiagnostic('loadListFieldTypeMap failed: ' + (error && error.message ? error.message : String(error)));
      return {};
    }
  }

  private async loadListFieldMetadataMap(viewFieldNames: string[]): Promise<{ [internalName: string]: IListFieldMetadata }> {
    if (!viewFieldNames || viewFieldNames.length === 0) {
      return {};
    }
    var endpoint = this.getWebUrl() + "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName)
      + "')/fields?$select=InternalName,TypeAsString,DisplayFormat,Choices,LookupList,LookupField,AllowMultipleValues";
    var response = await this.getJsonWithFallback(endpoint);
    if (!response.ok) {
      throw new Error('Unable to load field metadata. HTTP ' + String(response.status) + ' ' + String(response.statusText || ''));
    }
    var data = await response.json();
    var fields = toArray(data.value);
    if (fields.length === 0) {
      fields = toArray(data && data.d && data.d.results);
    }
    var requested: { [name: string]: boolean } = {};
    for (var requestedIndex = 0; requestedIndex < viewFieldNames.length; requestedIndex += 1) {
      requested[String(viewFieldNames[requestedIndex] || '').toLowerCase()] = true;
    }
    var map: { [internalName: string]: IListFieldMetadata } = {};
    for (var fieldIndex = 0; fieldIndex < fields.length; fieldIndex += 1) {
      var source = fields[fieldIndex] || {};
      var internalName = String(source.InternalName || '');
      if (!internalName || !requested[internalName.toLowerCase()]) {
        continue;
      }
      map[internalName.toLowerCase()] = {
        typeAsString: String(source.TypeAsString || ''),
        displayFormat: parseInt(String(source.DisplayFormat || '0'), 10) || 0,
        choices: toArray(source.Choices).map(function(choice: any) { return String(choice); }),
        lookupList: String(source.LookupList || '').replace(/^\{|\}$/g, ''),
        lookupField: String(source.LookupField || 'Title'),
        allowMultiple: source.AllowMultipleValues === true || String(source.TypeAsString || '').toLowerCase().indexOf('multi') >= 0
      };
    }
    return map;
  }

  private async loadListFieldTitleMap(): Promise<{ [internalName: string]: string }> {
    try {
      var endpoint = this.getWebUrl() + "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName) + "')/fields?$select=InternalName,Title";
      var response = await this.getJsonWithFallback(endpoint);
      if (!response.ok) {
        return {};
      }

      var data = await response.json();
      var fields = toArray(data.value);
      if (fields.length === 0) {
        fields = toArray(data && data.d && data.d.results);
      }

      var map: { [internalName: string]: string } = {};
      for (var i = 0; i < fields.length; i += 1) {
        var field = fields[i] || {};
        var internalName = String(field.InternalName || '');
        var title = String(field.Title || '');
        if (internalName && title) {
          map[internalName.toLowerCase()] = title;
        }
      }

      return map;
    } catch (error) {
      this.logDiagnostic('loadListFieldTitleMap failed: ' + (error && error.message ? error.message : String(error)));
      return {};
    }
  }

  private applyFieldDisplayNames(fields: IListFieldDefinition[], titleMap: { [internalName: string]: string }): IListFieldDefinition[] {
    return fields.map(function(field: IListFieldDefinition) {
      var internalName = String(field.RealFieldName || field.Name || '');
      var displayName = titleMap[internalName.toLowerCase()] || field.DisplayName || internalName;
      return {
        ...field,
        DisplayName: displayName
      };
    });
  }

  private applyFieldTypes(fields: IListFieldDefinition[], typeMap: { [internalName: string]: string }): IListFieldDefinition[] {
    return fields.map(function(field: IListFieldDefinition) {
      var internalName = String(field.RealFieldName || field.Name || '');
      return {
        ...field,
        TypeAsString: typeMap[internalName] || typeMap[internalName.toLowerCase()] || field.TypeAsString || '',
        DisplayFormat: this._fieldDisplayFormatMap[internalName.toLowerCase()]
      };
    }.bind(this));
  }

  private applyFieldMetadata(fields: IListFieldDefinition[], metadataMap: { [internalName: string]: IListFieldMetadata }): IListFieldDefinition[] {
    return fields.map(function(field: IListFieldDefinition) {
      var internalName = String(field.RealFieldName || field.Name || '');
      var metadata = metadataMap[internalName.toLowerCase()];
      if (!metadata) { return field; }
      return {
        ...field,
        TypeAsString: metadata.typeAsString || field.TypeAsString || '',
        DisplayFormat: metadata.displayFormat,
        Choices: metadata.choices,
        LookupList: metadata.lookupList,
        LookupField: metadata.lookupField,
        AllowMultipleValues: metadata.allowMultiple
      };
    });
  }

  private getRowFieldValue(row: any, field: IListFieldDefinition): any {
    var fieldName = field.Name || field.RealFieldName || '';
    var value = row[fieldName];
    if ((value === undefined || value === null || value === '') && field.RealFieldName) {
      value = row[field.RealFieldName];
    }
    return value;
  }

  private getUrlCellValue(row: any, field: IListFieldDefinition): { href: string; text: string } | null {
    var fieldType = String(field.TypeAsString || '').toLowerCase();
    if (fieldType !== 'url' && fieldType !== 'hyperlink') { return null; }

    var rawValue = this.getRowFieldValue(row, field);
    if (rawValue === undefined || rawValue === null || rawValue === '') { return null; }

    var href = '';
    var text = '';
    if (typeof rawValue === 'object') {
      href = String((rawValue as any).Url || (rawValue as any).url || '').trim();
      text = String((rawValue as any).Description || (rawValue as any).description || '').trim();
    } else {
      var rawText = String(rawValue).trim();
      if (rawText.indexOf('<') >= 0 && rawText.indexOf('>') >= 0) {
        var container = document.createElement('div');
        container.innerHTML = rawText;
        var anchor = container.querySelector('a');
        if (anchor) {
          href = String(anchor.getAttribute('href') || '').trim();
          text = String(anchor.textContent || '').trim();
        }
      }
      if (!href) {
        var descriptionSeparator = rawText.indexOf(', ');
        href = descriptionSeparator > 0 ? rawText.substring(0, descriptionSeparator).trim() : rawText;
        text = descriptionSeparator > 0 ? rawText.substring(descriptionSeparator + 2).trim() : '';
      }
    }

    if (!href || /^\s*(?:javascript|data|vbscript):/i.test(href)) { return null; }
    return { href: href, text: text || href };
  }

  private stringifyCellValue(value: any): string {
    if (value === undefined || value === null || value === '') {
      return '';
    }

    if (typeof value === 'boolean') {
      return value ? strings.RuntimeBooleanYes : strings.RuntimeBooleanNo;
    }

    if (Array.isArray(value)) {
      var listValues: string[] = [];
      for (var i = 0; i < value.length; i += 1) {
        var itemText = this.stringifyCellValue(value[i]);
        if (itemText) {
          listValues.push(itemText);
        }
      }
      return listValues.join('; ');
    }

    if (typeof value === 'string') {
      // RenderListDataAsStream can return Person/Lookup fields as JSON-encoded strings.
      var trimmedValue = decodeHtmlEntities(value.trim());
      if (trimmedValue.length > 0 && (trimmedValue.charAt(0) === '{' || trimmedValue.charAt(0) === '[')) {
        var parsedJsonValue = tryParseObject(trimmedValue);
        if (parsedJsonValue && typeof parsedJsonValue === 'object') {
          return this.stringifyCellValue(parsedJsonValue);
        }
        var serializedDisplayValue = getSerializedDisplayValue(trimmedValue);
        if (serializedDisplayValue) {
          return serializedDisplayValue;
        }
      }
      return trimmedValue;
    }

    if (typeof value === 'object') {
      if (Array.isArray((value as any).results)) {
        return this.stringifyCellValue((value as any).results);
      }
      if ((value as any).lookupValue !== undefined && (value as any).lookupValue !== null) {
        return String((value as any).lookupValue);
      }
      if ((value as any).DisplayName) {
        return String((value as any).DisplayName);
      }
      if ((value as any).displayName) {
        return String((value as any).displayName);
      }
      if ((value as any).Title) {
        return String((value as any).Title);
      }
      if ((value as any).LookupValue) {
        return String((value as any).LookupValue);
      }
      if ((value as any).title) {
        return String((value as any).title);
      }
      if ((value as any).Name) {
        return String((value as any).Name);
      }
      if ((value as any).name) {
        return String((value as any).name);
      }
      if ((value as any).Email) {
        return String((value as any).Email);
      }
      if ((value as any).email) {
        return String((value as any).email);
      }
      if ((value as any).Url) {
        return String((value as any).Url);
      }
      if ((value as any).Id !== undefined && (value as any).Id !== null) {
        return String((value as any).Id);
      }
      try {
        return JSON.stringify(value);
      } catch (_jsonError) {
        return String(value);
      }
    }

    return String(value);
  }

  private formatDateCellValue(value: any, field: IListFieldDefinition, row?: any): string {
    if (String(field.TypeAsString || '') === 'Attachments') {
      return String(this.getAttachmentCountForRow(row, value));
    }

    var rawValue = this.stringifyCellValue(value);
    if (String(field.TypeAsString || '').toLowerCase() !== 'datetime') {
      return rawValue;
    }

    var dateOnlyMatch = field.DisplayFormat === 0 ? /^(\d{4})-(\d{2})-(\d{2})/.exec(rawValue) : null;
    var dateValue = new Date(rawValue);
    if (isNaN(dateValue.getTime())) {
      return rawValue;
    }

    var month = dateOnlyMatch ? dateOnlyMatch[2] : String(dateValue.getMonth() + 1);
    var day = dateOnlyMatch ? dateOnlyMatch[3] : String(dateValue.getDate());
    var year = dateOnlyMatch ? dateOnlyMatch[1] : String(dateValue.getFullYear());
    var monthPadded = padTwoDigits(Number(month));
    var dayPadded = padTwoDigits(Number(day));

    // Date-only fields build named tokens from the corrected local date to avoid a UTC day shift.
    var namedTokenDate = dateOnlyMatch ? new Date(Number(year), Number(month) - 1, Number(day)) : dateValue;

    var hours = dateValue.getHours();
    var twelveHour = hours % 12 || 12;
    var tokenValues: { [token: string]: string } = {
      YYYY: year,
      YY: year.length > 2 ? year.substring(year.length - 2) : year,
      MMMM: namedTokenDate.toLocaleString(undefined, { month: 'long' }),
      MMM: namedTokenDate.toLocaleString(undefined, { month: 'short' }),
      MM: monthPadded,
      M: String(Number(month)),
      DD: dayPadded,
      D: String(Number(day)),
      dddd: namedTokenDate.toLocaleString(undefined, { weekday: 'long' }),
      ddd: namedTokenDate.toLocaleString(undefined, { weekday: 'short' }),
      HH: padTwoDigits(hours),
      H: String(hours),
      hh: padTwoDigits(twelveHour),
      h: String(twelveHour),
      mm: padTwoDigits(dateValue.getMinutes()),
      ss: padTwoDigits(dateValue.getSeconds()),
      tt: hours >= 12 ? 'PM' : 'AM'
    };

    var dateText: string;
    if (this.props.dateDisplayFormat === 'custom') {
      dateText = applyTextCase(
        applyDateFormatPattern(String(this.props.dateCustomFormat || '').trim() || 'MM/DD/YYYY', tokenValues),
        String(this.props.dateCustomFormatCase || '')
      );
    } else if (this.props.dateDisplayFormat === 'dmy') {
      dateText = dayPadded + '/' + monthPadded + '/' + year;
    } else if (this.props.dateDisplayFormat === 'ymd') {
      dateText = year + '-' + monthPadded + '-' + dayPadded;
    } else {
      dateText = monthPadded + '/' + dayPadded + '/' + year;
    }

    if (field.DisplayFormat === 0) {
      return dateText;
    }

    var minutes = padTwoDigits(dateValue.getMinutes());
    if (this.props.timeDisplayFormat === 'custom') {
      // Custom time format fully controls the combined output so date/time tokens can be freely interleaved.
      return applyTextCase(
        applyDateFormatPattern(String(this.props.timeCustomFormat || '').trim() || 'MM/DD/YYYY HH:mm', tokenValues),
        String(this.props.timeCustomFormatCase || '')
      );
    }
    if (this.props.timeDisplayFormat === '12hour') {
      var period = hours >= 12 ? 'PM' : 'AM';
      return dateText + ' ' + (twelveHour < 10 ? '0' : '') + String(twelveHour) + ':' + minutes + ' ' + period;
    }

    return dateText + ' ' + (hours < 10 ? '0' : '') + String(hours) + ':' + minutes;
  }

  private isMeaningfulCellValue(value: any): boolean {
    if (value === undefined || value === null) {
      return false;
    }

    var text = this.stringifyCellValue(value).replace(/<[^>]*>/g, '').replace(/&nbsp;/gi, '').trim();
    return text.length > 0;
  }

  private filterRenderableRows(rows: any[], visibleFields: IListFieldDefinition[]): any[] {
    var filtered: any[] = [];

    for (var i = 0; i < rows.length; i += 1) {
      var row = rows[i] || {};
      if (this.getRowItemId(row) > 0) {
        filtered.push(row);
        continue;
      }
      var hasVisibleValue = false;
      for (var j = 0; j < visibleFields.length; j += 1) {
        var field = visibleFields[j];
        var fieldName = String(field.Name || field.RealFieldName || '');
        var realFieldName = String(field.RealFieldName || '');
        var candidateValue = row[fieldName];

        if ((candidateValue === undefined || candidateValue === null || candidateValue === '') && realFieldName) {
          candidateValue = row[realFieldName];
        }

        if (this.isMeaningfulCellValue(candidateValue)) {
          hasVisibleValue = true;
          break;
        }
      }

      // Rows without a standard item ID still require visible content.
      if (hasVisibleValue) {
        filtered.push(row);
      }
    }

    return filtered;
  }

  private async loadRowsFromItemsEndpoint(viewFieldNames: string[], itemIds?: number[]): Promise<{ rows: any[]; fields: IListFieldDefinition[] }> {
    var fieldTypeMap = await this.loadListFieldTypeMap(viewFieldNames);
    var selectFields = ['ID'];
    var expandFields: string[] = [];
    for (var i = 0; i < viewFieldNames.length; i += 1) {
      var fieldName = String(viewFieldNames[i] || '');
      if (!fieldName) {
        continue;
      }

      var fieldType = String(fieldTypeMap[fieldName] || '');
      if (isExpandableFieldType(fieldType)) {
        if (selectFields.indexOf(fieldName + '/Id') < 0) {
          selectFields.push(fieldName + '/Id');
        }
        if (selectFields.indexOf(fieldName + '/Title') < 0) {
          selectFields.push(fieldName + '/Title');
        }
        if (expandFields.indexOf(fieldName) < 0) {
          expandFields.push(fieldName);
        }
      } else if (selectFields.indexOf(fieldName) < 0) {
        selectFields.push(fieldName);
      }
    }

    var endpoint = this.getWebUrl() + "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName) + "')/items?$top=" + String(this.props.isEditMode ? 5 : 200);
    if (itemIds && itemIds.length > 0) {
      endpoint += '&$filter=' + encodeURIComponent(itemIds.map(function(itemId: number) {
        return 'ID eq ' + String(itemId);
      }).join(' or '));
    }
    if (selectFields.length > 0) {
      endpoint += '&$select=' + encodeURIComponent(selectFields.join(','));
    }
    if (expandFields.length > 0) {
      endpoint += '&$expand=' + encodeURIComponent(expandFields.join(','));
    }

    var response = await this.getJsonWithFallback(endpoint);
    this.logDiagnostic('Items endpoint fallback executed. Url=' + endpoint + ', ok=' + String(response.ok));

    if (!response.ok) {
      return { rows: [], fields: [] };
    }

    var data = await response.json();
    var rows = toArray(data.value);
    if (rows.length === 0) {
      rows = toArray(data && data.d && data.d.results);
    }

    if (itemIds && itemIds.length > 0 && rows.length > 1) {
      rows.sort(function(left: any, right: any) {
        return itemIds.indexOf(toPositiveInt(left.ID || left.Id || left.id))
          - itemIds.indexOf(toPositiveInt(right.ID || right.Id || right.id));
      });
    }

    var fields: IListFieldDefinition[] = [];
    if (viewFieldNames.length > 0) {
      for (var v = 0; v < viewFieldNames.length; v += 1) {
        var viewFieldName = String(viewFieldNames[v] || '');
        if (viewFieldName && !isSystemItemKey(viewFieldName)) {
          fields.push({ Name: viewFieldName, DisplayName: viewFieldName });
        }
      }
    } else if (rows.length > 0) {
      var firstRow = rows[0] || {};
      for (var key in firstRow) {
        if (firstRow.hasOwnProperty(key) && !isSystemItemKey(key)) {
          fields.push({ Name: key, DisplayName: key });
        }
      }
    }

    return {
      rows: rows,
      fields: fields
    };
  }

  private getRuntimeFilterFieldNames(): string[] {
    var conditions = this.parsePresetFilterConditions();

    var fieldNames: string[] = [];
    var seen: { [fieldName: string]: boolean } = {};
    for (var i = 0; i < conditions.length; i += 1) {
      var fieldName = String(conditions[i] && conditions[i].field || '').trim();
      var normalizedName = fieldName.toLowerCase();
      if (fieldName && !seen[normalizedName]) {
        fieldNames.push(fieldName);
        seen[normalizedName] = true;
      }
    }
    return fieldNames;
  }

  private mergeHydratedRows(rows: any[], hydratedRows: any[]): any[] {
    var hydratedById: { [itemId: number]: any } = {};
    for (var i = 0; i < hydratedRows.length; i += 1) {
      var hydratedId = this.getRowItemId(hydratedRows[i]);
      if (hydratedId > 0) { hydratedById[hydratedId] = hydratedRows[i]; }
    }
    return rows.map((row: any) => {
      var itemId = this.getRowItemId(row);
      return hydratedById[itemId] ? Object.assign({}, row, hydratedById[itemId]) : row;
    });
  }

  private async loadAttachmentCounts(itemIds: number[]): Promise<{ [itemId: number]: number }> {
    var counts: { [itemId: number]: number } = {};
    var uniqueItemIds = itemIds.filter(function(itemId: number, index: number) {
      return itemId > 0 && itemIds.indexOf(itemId) === index;
    });
    if (uniqueItemIds.length === 0) {
      return counts;
    }

    try {
      var endpoint = this.getWebUrl() + "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName) + "')/items"
        + '?$top=200&$select=ID,AttachmentFiles&$expand=AttachmentFiles'
        + '&$filter=' + encodeURIComponent(uniqueItemIds.map(function(itemId: number) {
          return 'ID eq ' + String(itemId);
        }).join(' or '));
      var response = await this.getJsonWithFallback(endpoint);
      if (!response.ok) {
        return counts;
      }

      var data = await response.json();
      var items = toArray(data.value);
      if (items.length === 0) {
        items = toArray(data && data.d && data.d.results);
      }

      for (var i = 0; i < items.length; i += 1) {
        var item = items[i];
        var itemId = toPositiveInt(item.ID || item.Id || item.id);
        var attachmentFiles = item.AttachmentFiles && item.AttachmentFiles.results ? item.AttachmentFiles.results : item.AttachmentFiles;
        counts[itemId] = Array.isArray(attachmentFiles) ? attachmentFiles.length : 0;
      }
    } catch (attachmentCountError) {
      this.logDiagnostic('loadAttachmentCounts failed: ' + (attachmentCountError && attachmentCountError.message ? attachmentCountError.message : String(attachmentCountError)));
    }

    return counts;
  }

  private isLibraryBrowsing(): boolean {
    return this.props.matchingDocumentFolders === true || !!this.state.libraryRoot
      || (this._libraryTypeKey === this.getWebUrl() + '|' + this.props.listName && this._libraryIsDocumentLibrary);
  }

  private loadLibraryType(): Promise<boolean> {
    var key = this.getWebUrl() + '|' + this.props.listName;
    if (this._libraryTypeKey !== key || !this._libraryTypePromise) {
      this._libraryTypeKey = key;
      this._libraryIsDocumentLibrary = false;
      this._libraryTypePromise = detectDocumentLibrary(this.getWebUrl(), this.props.listName, (url) => this.getJsonWithFallback(url))
        .then((isLibrary) => {
          if (this._libraryTypeKey === key) { this._libraryIsDocumentLibrary = isLibrary; this.updateLibraryRefreshTimer(); }
          return isLibrary;
        }, (error) => {
          if (this._libraryTypeKey === key) { this._libraryTypePromise = undefined; }
          throw error;
        });
    }
    return this._libraryTypePromise;
  }

  private updateLibraryRefreshTimer(): void {
    if (this._libraryRefreshTimer) { window.clearInterval(this._libraryRefreshTimer); this._libraryRefreshTimer = 0; }
    if (this.isLibraryBrowsing() && !this.props.isEditMode) {
      this._libraryRefreshTimer = window.setInterval(() => this.loadRows(), 300000);
    }
  }

  private async loadLibraryRows(): Promise<void> {
    if (this._libraryLoading || this.state.deleting) {
      this._libraryRefreshPending = true;
      this.setState({ libraryNotice: strings.RuntimeLibraryRefreshPending });
      return;
    }
    var requestId = ++this._loadRowsRequestId;
    var scoped = this.isFolderScopedLibrary();
    var prune = !scoped && this.props.matchingDocumentFolders === true;
    var previousTime = this._filterReferenceTime;
    var time = new Date().getTime();
    this._libraryLoading = true;
    this._libraryRefreshPending = false;
    this.setState({ loading: !this.state.libraryRoot, libraryError: '', error: null });
    try {
      validateLibraryFilterJson([this.props.filterJson, this.state.runtimeFilterJson, this.props.externalFilterJson]);
      var selectedViewId = this.state.selectedViewId
        || await defaultLibraryViewId(this.getWebUrl(), this.props.listName, (url) => this.getJsonWithFallback(url));
      var names = await this.loadSelectedViewFieldNames(selectedViewId);
      if (!names.length) { throw new Error('Unable to load source library view columns.'); }
      (this.props.viewColumns || []).forEach((column) => {
        if (selectedViewId === this.props.defaultViewId && column.fieldName && names.indexOf(column.fieldName) < 0) { names.push(column.fieldName); }
      });
      var supportNames = this.getRuntimeFilterFieldNames().concat(Object.keys(this.state.columnFilters));
      var groupingConfig = this.getGroupingConfig();
      if (groupingConfig.enabled) {
        [groupingConfig.field1, groupingConfig.field2].forEach(function(fieldName: string): void {
          if (fieldName && supportNames.indexOf(fieldName) < 0) { supportNames.push(fieldName); }
        });
      }
      var conditions = this.parsePresetFilterConditions();
      var viewXml = await this.loadSelectedViewXml(selectedViewId, names);
      if (this.isExternalServerSearch(this.props.externalFilterJson, this.props.externalSearchExecutionMode)) {
        viewXml = this.applyExternalServerSearchToViewXml(viewXml || '<View/>');
      }
      var snapshot = await loadLibraryDocuments({
        webUrl: this.getWebUrl(), listName: this.props.listName, fields: names.concat(supportNames),
        viewXml: viewXml, conditions: conditions, time: time, batchSize: this.props.fetchBatchSize,
        folder: scoped ? this.state.libraryFolder || '' : undefined,
        get: (url) => this.getJsonWithFallback(url), post: (url, body) => this.postJsonWithFallback(url, body),
        extract: extractRenderRowsAndFields, current: () => requestId === this._loadRowsRequestId
      });
      var fields = this.getFieldsForConsumption(snapshot.fields, names);
      var needed = supportNames.concat(conditions.map(function(condition: IPresetFilterCondition): string { return condition.field; }));
      var neededKeys = needed.map(function(name: string): string { return name.toLowerCase(); });
      snapshot.metadata.forEach(function(source: any): void {
        if ((neededKeys.indexOf(String(source.InternalName).toLowerCase()) >= 0 || neededKeys.indexOf(String(source.Title).toLowerCase()) >= 0)
          && !fields.some(function(field: IListFieldDefinition): boolean {
          return String(field.RealFieldName || field.Name).toLowerCase() === String(source.InternalName).toLowerCase();
        })) { fields.push({ Name: source.InternalName, RuntimeFilterOnly: true }); }
      });
      var metadata = await this.loadListFieldMetadataMap(fields.map((field) => this.getFieldKey(field)));
      fields = this.applyFieldMetadata(fields, metadata);
      fields.forEach(function(field: IListFieldDefinition): void {
        var source = snapshot.metadata.filter(function(item: any): boolean {
          return String(item.InternalName).toLowerCase() === String(field.RealFieldName || field.Name).toLowerCase();
        })[0];
        if (source) { field.TypeAsString = source.TypeAsString; field.DisplayFormat = source.DisplayFormat; field.DisplayName = source.Title; }
      });
      var matches: any[];
      conditions.forEach((condition) => {
        var known = fields.some((field) => String(field.RealFieldName || field.Name).toLowerCase() === condition.field.toLowerCase()
          || String(field.DisplayName).toLowerCase() === condition.field.toLowerCase());
        if (!known) { throw new Error('Unknown filter field: ' + condition.field); }
      });
      this._filterReferenceTime = time;
      try { matches = this.getProcessedRows(snapshot.rows, fields); }
      finally { this._filterReferenceTime = previousTime; }
      var folders = scoped
        ? await loadChildFolders(this.getWebUrl(), snapshot.root, snapshot.folder, (url) => this.getJsonWithFallback(url),
          () => requestId === this._loadRowsRequestId, this.props.fetchBatchSize)
        : prune
        ? await loadAncestorFolders(this.getWebUrl(), snapshot.root, matches, (url) => this.getJsonWithFallback(url))
        : await loadLibraryFolders(this.getWebUrl(), this.props.listName, snapshot.root, matches,
          (url) => this.getJsonWithFallback(url), () => requestId === this._loadRowsRequestId, this.props.fetchBatchSize);
      if (requestId !== this._loadRowsRequestId) { return; }
      var current = scoped ? snapshot.folder
        : nearestFolder(snapshot.root, this.state.libraryFolder || snapshot.root, folders.map(function(folder): string { return folder.path; }));
      var notice = this.state.libraryFolder && current !== this.state.libraryFolder ? strings.RuntimeLibraryFolderGone : '';
      if (this.state.selectedItemId > 0 && !matches.some((row) => this.getRowItemId(row) === this.state.selectedItemId)) {
        notice += (notice ? ' ' : '') + strings.RuntimeLibrarySelectionGone;
      }
      this._filterReferenceTime = time;
      this.setState({ fields: fields, rows: snapshot.rows, libraryDocuments: matches, libraryRoot: snapshot.root, libraryFolder: current,
        libraryFolders: folders, libraryFolderLoaded: current, libraryFolderScoped: scoped, libraryViewFlat: snapshot.flat,
        libraryNotice: notice, libraryError: '', loading: false, nextPageHref: '',
        currentPage: current === this.state.libraryFolder ? this.state.currentPage : 0 },
        () => this.reportFilteredCount());
    } catch (error) {
      if (requestId !== this._loadRowsRequestId) { return; }
      console.error('[ListControl] Library refresh failed.', error);
      this.setState({ loading: false, libraryError: strings.RuntimeLibraryRefreshFailed + ' ' + String(error && error.message || error) });
    } finally {
      this._libraryLoading = false;
      if (this._libraryRefreshPending && this.isLibraryBrowsing()) {
        this._libraryRefreshPending = false;
        this.loadRows();
      }
    }
  }

  private navigateLibraryFolder(path: string): void {
    if (this.state.deleting) { this.setState({ libraryNotice: strings.RuntimeLibraryRefreshPending }); return; }
    if (this.isFolderScopedLibrary()) { this._loadRowsRequestId += 1; }
    this.setState({ libraryFolder: path, currentPage: 0, selectedItemId: 0, selectedMode: 'view', libraryNotice: '', navigationError: '',
      rows: this.isFolderScopedLibrary() ? [] : this.state.rows,
      libraryDocuments: this.isFolderScopedLibrary() ? [] : this.state.libraryDocuments,
      libraryFolders: this.isFolderScopedLibrary() ? [] : this.state.libraryFolders,
      loading: this.isFolderScopedLibrary() }, () => { if (this.isFolderScopedLibrary()) { this.loadRows(); } });
    this.props.onSelectionChange(0, 'view');
  }

  private isFolderScopedLibrary(): boolean {
    return this.props.libraryLoadingMode ? this.props.libraryLoadingMode === 'folder' : this.props.matchingDocumentFolders !== true;
  }

  private getLibraryCountLabel(count: number, footer: boolean): string {
    if (this.state.libraryViewFlat) {
      if (this.state.libraryFolderScoped && this.state.libraryFolderLoaded !== this.state.libraryFolder) { return strings.RuntimeLibraryFolderNotLoaded; }
      return formatString(count === 1 ? strings.RuntimeLibraryViewFileCountSingular : strings.RuntimeLibraryViewFileCount, count);
    }
    if (this.state.libraryFolderScoped === true || (this.state.libraryFolderScoped === undefined && this.isFolderScopedLibrary())) {
      if (this.state.libraryFolderLoaded !== this.state.libraryFolder) { return strings.RuntimeLibraryFolderNotLoaded; }
      return formatString(count === 1 ? strings.RuntimeLibraryFolderFileCountSingular : strings.RuntimeLibraryFolderFileCount, count);
    }
    return formatString(footer
      ? (count === 1 ? strings.RuntimeLibraryFileCountSingular : strings.RuntimeLibraryFileCount)
      : (count === 1 ? strings.RuntimeLibraryDocumentCountSingular : strings.RuntimeLibraryDocumentCount), count);
  }

  private renderLibraryNavigation(): React.ReactNode {
    if (!this.isLibraryBrowsing() || !this.state.libraryRoot) { return undefined; }
    var root = this.state.libraryRoot;
    var current = this.state.libraryFolder || root;
    var fileCount = this.getProcessedRows().length;
    var parts = current.substring(root.length).split('/').filter(function(part: string): boolean { return !!part; });
    var paths = [root];
    parts.forEach(function(part: string): void { paths.push(paths[paths.length - 1] + '/' + part); });
    return <div className="lc-library-navigation">
      <nav aria-label={strings.RuntimeLibraryBreadcrumb}>
        <button type="button" className={this.getCommandButtonClass('lc-library-up', true)} disabled={current === root}
          title={strings.RuntimeLibraryUp} aria-label={strings.RuntimeLibraryUp}
          onClick={() => this.navigateLibraryFolder(current.substring(0, current.lastIndexOf('/')))}>
          {this.renderCommandContent('Up', strings.RuntimeLibraryUp, true)}</button>
        {paths.map((path, index) => <span key={path} className="lc-library-path-part">
          {index > 0 && <span className="lc-library-separator" aria-hidden="true">{'\\'}</span>}
          {this.renderLibraryFolderLink(path, index === 0 ? this.props.listName : parts[index - 1], path === current, index === 0)}
        </span>)}
      </nav>
      <details className="lc-library-folders">
        <summary>{strings.RuntimeLibraryBrowseFolders}</summary>
        <ul>{folderLevel(root, current, [], this.state.libraryFolders || [], false).map((row) =>
          <li key={row.libraryFolder.path}>{this.renderLibraryFolderLink(row.libraryFolder.path, row.libraryFolder.name)}</li>)}</ul>
      </details>
      <div role="status">{this.getLibraryCountLabel(fileCount, false)}</div>
    </div>;
  }

  private renderLibraryFolderLink(path: string, label: string, current: boolean = false, showIcon: boolean = true): JSX.Element {
    return <a className="lc-item-link lc-library-folder-link" href={documentUrl(this.getWebUrl(), path)}
      title={label} aria-label={label} aria-current={current ? 'page' : undefined}
      onClick={(event) => {
        event.preventDefault();
        event.stopPropagation();
        this.navigateLibraryFolder(path);
      }}
      onKeyDown={(event) => {
        if (event.key === ' ' || event.key === 'Spacebar') {
          event.preventDefault();
          event.stopPropagation();
          this.navigateLibraryFolder(path);
        }
      }}>
      {showIcon && <img className="lc-library-folder-icon" src={this.getWebUrl() + '/_layouts/15/images/folder.gif'} alt="" aria-hidden="true" />}
      <span>{label}</span>
    </a>;
  }

  private async loadRows(): Promise<void> {
    if (!this.props.listName) {
      this.setState({ loading: false, error: null, fields: [], rows: [] });
      return;
    }
    var sourceName = this.props.listName;
    var sourceRequestId = this._loadRowsRequestId;
    try {
      var isLibrary = this.props.matchingDocumentFolders === true || await this.loadLibraryType();
      if (sourceName !== this.props.listName || sourceRequestId !== this._loadRowsRequestId) { return; }
      if (isLibrary) { await this.loadLibraryRows(); return; }
    } catch (error) {
      if (sourceName !== this.props.listName || sourceRequestId !== this._loadRowsRequestId) { return; }
      console.error('[ListControl] List type discovery failed.', error);
      this.setState({ loading: false, error: String(error && error.message || error) });
      return;
    }
    this._filterReferenceTime = new Date().getTime();

    var requestId = ++this._loadRowsRequestId;
    this.logDiagnostic('Starting loadRows. requestId=' + String(requestId) + ', listName=' + String(this.props.listName) + ', selectedViewId=' + String(this.state.selectedViewId || '(none)'));
    this.setState({ loading: true, loadingMore: false, nextPageHref: '', error: null });

    try {
      var baseEndpoint = this.getWebUrl() + "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName) + "')/RenderListDataAsStream";
      var selectedViewId = this.state.selectedViewId;
      var viewFieldNames = await this.loadSelectedViewFieldNames(selectedViewId);
      if (selectedViewId === this.props.defaultViewId && this.props.viewColumns) {
        var configuredFieldNames = this.props.viewColumns.map(function(column: IListControlColumnConfiguration) {
          return String(column.fieldName || '');
        }).filter(function(fieldName: string) {
          return !!fieldName;
        });
        configuredFieldNames.forEach(function(fieldName: string) {
          var normalizedFieldName = fieldName.toLowerCase();
          var alreadyIncluded = viewFieldNames.some(function(existingFieldName: string) {
            return String(existingFieldName || '').toLowerCase() === normalizedFieldName;
          });
          if (!alreadyIncluded) {
            viewFieldNames.push(fieldName);
          }
        });
      }
      var selectedViewXml = await this.loadSelectedViewXml(selectedViewId, viewFieldNames);
      var runtimeFilterFieldNames = this.getRuntimeFilterFieldNames();
      var groupingConfig = this.getGroupingConfig();
      if (groupingConfig.enabled) {
        [groupingConfig.field1, groupingConfig.field2].forEach(function(fieldName: string): void {
          if (fieldName && runtimeFilterFieldNames.indexOf(fieldName) < 0 && !viewFieldNames.some(function(name: string): boolean {
            return name.toLowerCase() === fieldName.toLowerCase();
          })) { runtimeFilterFieldNames.push(fieldName); }
        });
      }
      this._pagingRuntimeFilterFieldNames = runtimeFilterFieldNames.slice(0);

      var body: any = {
        parameters: {
          RenderOptions: 7
        }
      };
      var requestViewXml = this.addFieldsToViewXml(selectedViewXml || '<View></View>', viewFieldNames.concat(runtimeFilterFieldNames));
      if (this.isExternalServerSearch(this.props.externalFilterJson, this.props.externalSearchExecutionMode)) {
        requestViewXml = this.applyExternalServerSearchToViewXml(requestViewXml);
        this.logDiagnostic('Server search CAML: ' + requestViewXml);
      }
      body.parameters.ViewXml = this.applyFetchBatchSize(requestViewXml);
      this._pagingEndpoint = baseEndpoint;
      this._pagingRequestBody = body;

      var selectedRows: any[] = [];
      var selectedFields: IListFieldDefinition[] = [];
      var nextPageHref = '';
      var lastError: string = '';
      var hadSuccessfulResponse = false;
      var requestUrls = [baseEndpoint];

      for (var requestIndex = 0; requestIndex < requestUrls.length; requestIndex += 1) {
        var requestUrl = requestUrls[requestIndex];
        var response = await this.postJsonWithFallback(requestUrl, body);

        if (!response.ok) {
          var errorText = '';
          try {
            errorText = await response.text();
          } catch (_readError) {
            errorText = '';
          }
          lastError = 'Failed to load list view data. HTTP ' + String(response.status) + ' ' + response.statusText + (errorText ? (': ' + errorText) : '');
          continue;
        }

        hadSuccessfulResponse = true;

        var data = await response.json();
        var extracted = extractRenderRowsAndFields(data);
        nextPageHref = this.props.isEditMode ? '' : extracted.nextHref;
        this.logDiagnostic('RenderListDataAsStream parsed. rows=' + String(extracted.rows.length) + ', fields=' + String(extracted.fields.length));

        if (selectedFields.length === 0 && extracted.fields.length > 0) {
          selectedFields = extracted.fields;
        }

        if (extracted.rows.length > 0 || requestIndex === requestUrls.length - 1) {
          selectedRows = extracted.rows;
          if (selectedFields.length === 0) {
            selectedFields = extracted.fields;
          }
          break;
        }
      }

      if (!hadSuccessfulResponse) {
        throw new Error(lastError || 'Failed to load list view data.');
      }

      var rows = selectedRows;
      var fields = selectedFields;
      if (rows.length === 0 && !selectedViewId) {
        var itemsFallback = await this.loadRowsFromItemsEndpoint(viewFieldNames);
        rows = itemsFallback.rows;

        if (fields.length === 0) {
          fields = itemsFallback.fields;
        }
      }

      var runtimeSupportFields: IListFieldDefinition[] = [];
      if (runtimeFilterFieldNames.length > 0 && rows.length > 0) {
        var runtimeItemIds = rows.map((row: any) => this.getRowItemId(row)).filter(function(itemId: number) { return itemId > 0; });
        var runtimeItems = await this.loadRowsFromItemsEndpoint(runtimeFilterFieldNames, runtimeItemIds);
        rows = this.mergeHydratedRows(rows, runtimeItems.rows);
        runtimeSupportFields = runtimeItems.fields;
      }

      var visibleFields = this.getFieldsForConsumption(fields, viewFieldNames);
      var existingFieldNames: { [fieldName: string]: boolean } = {};
      visibleFields.forEach(function(field: IListFieldDefinition) {
        existingFieldNames[String(field.RealFieldName || field.Name || '').toLowerCase()] = true;
        existingFieldNames[String(field.Name || '').toLowerCase()] = true;
      });
      runtimeSupportFields.forEach(function(field: IListFieldDefinition) {
        var supportFieldName = String(field.RealFieldName || field.Name || '').toLowerCase();
        if (runtimeFilterFieldNames.map(function(name: string) { return name.toLowerCase(); }).indexOf(supportFieldName) >= 0 && !existingFieldNames[supportFieldName]) {
          visibleFields.push(Object.assign({}, field, { RuntimeFilterOnly: true }));
          existingFieldNames[supportFieldName] = true;
        }
      });
      var fieldTitleMap = await this.loadListFieldTitleMap();
      var visibleFieldNames = visibleFields.map((field: IListFieldDefinition) => this.getFieldKey(field));
      var fieldTypeMap = await this.loadListFieldTypeMap(visibleFieldNames);
      var fieldMetadataMap = await this.loadListFieldMetadataMap(visibleFieldNames);
      visibleFields = this.applyFieldDisplayNames(visibleFields, fieldTitleMap);
      visibleFields = this.applyFieldTypes(visibleFields, fieldTypeMap);
      visibleFields = this.applyFieldMetadata(visibleFields, fieldMetadataMap);
      var renderableRows = this.filterRenderableRows(rows, visibleFields);

      if (requestId !== this._loadRowsRequestId) {
        this.logDiagnostic('Ignoring stale loadRows result. requestId=' + String(requestId) + ', latestRequestId=' + String(this._loadRowsRequestId));
        return;
      }

      var hasAttachmentsField = visibleFields.some(function(field: IListFieldDefinition) {
        return String(field.TypeAsString || '') === 'Attachments';
      });
      var attachmentCountsByItemId = hasAttachmentsField
        ? await this.loadAttachmentCounts(renderableRows.map((row: any) => this.getRowItemId(row)))
        : {};

      if (requestId !== this._loadRowsRequestId) {
        this.logDiagnostic('Ignoring stale loadRows result after attachment count fetch. requestId=' + String(requestId) + ', latestRequestId=' + String(this._loadRowsRequestId));
        return;
      }

      this.setState({
        fields: visibleFields,
        rows: renderableRows,
        loadingMore: false,
        nextPageHref: nextPageHref,
        attachmentCountsByItemId: attachmentCountsByItemId,
        loading: false,
        error: null
      }, () => {
        if (this.props.externalFilterJson) {
          this.reportFilteredCount(true);
        }
        if (!this.props.isEditMode && (this.parsePresetFilterConditions().length > 0 || this.getGroupingConfig().enabled)
          && this.state.nextPageHref
          && !this.isExternalServerSearch(this.props.externalFilterJson, this.props.externalSearchExecutionMode)) {
          this.loadAllRemainingRows();
        }
      });
      this.logDiagnostic('loadRows completed. visibleFields=' + String(visibleFields.length) + ', renderableRows=' + String(renderableRows.length));
    } catch (error) {
      var loadError: any = error as any;
      if (requestId !== this._loadRowsRequestId) {
        this.logDiagnostic('Ignoring stale loadRows failure. requestId=' + String(requestId) + ', latestRequestId=' + String(this._loadRowsRequestId));
        return;
      }
      this.setState({
        loading: false,
        loadingMore: false,
        nextPageHref: '',
        error: loadError && loadError.message ? loadError.message : 'Failed to load data.',
        fields: [],
        rows: []
      });
      this.logDiagnostic('loadRows failed: ' + (loadError && loadError.message ? loadError.message : String(loadError)));
    }
  }

  private applyFetchBatchSize(viewXml: string): string {
    var parser = new DOMParser();
    var xmlDocument = parser.parseFromString(String(viewXml || '<View></View>'), 'text/xml');
    var viewElement = xmlDocument.documentElement;
    var rowLimits = viewElement.getElementsByTagName('RowLimit');
    var rowLimit = rowLimits.length > 0 ? rowLimits[0] : xmlDocument.createElement('RowLimit');
    rowLimit.setAttribute('Paged', 'TRUE');
    while (rowLimit.firstChild) {
      rowLimit.removeChild(rowLimit.firstChild);
    }
    rowLimit.appendChild(xmlDocument.createTextNode(String(this.props.isEditMode ? 5 : this.props.fetchBatchSize)));
    if (rowLimits.length === 0) {
      viewElement.appendChild(rowLimit);
    }
    return new XMLSerializer().serializeToString(xmlDocument);
  }

  private async loadNextBatch(): Promise<boolean> {
    if (this.state.loadingMore || !this.state.nextPageHref || !this._pagingEndpoint || !this._pagingRequestBody) {
      return false;
    }
    var requestId = this._loadRowsRequestId;
    this.setState({ loadingMore: true });
    try {
      var parameters: any = {};
      var sourceParameters = this._pagingRequestBody.parameters || {};
      for (var parameterName in sourceParameters) {
        if (Object.prototype.hasOwnProperty.call(sourceParameters, parameterName)) {
          parameters[parameterName] = sourceParameters[parameterName];
        }
      }
      parameters.Paging = String(this.state.nextPageHref).replace(/^\?/, '');
      var response = await this.postJsonWithFallback(this._pagingEndpoint, { parameters: parameters });
      if (!response.ok) {
        this.setState({ loadingMore: false });
        return false;
      }
      var extracted = extractRenderRowsAndFields(await response.json());
      if (requestId !== this._loadRowsRequestId) {
        return false;
      }
      var nextRows = extracted.rows;
      if (this._pagingRuntimeFilterFieldNames.length > 0 && nextRows.length > 0) {
        var runtimeItemIds = nextRows.map((row: any) => this.getRowItemId(row)).filter(function(itemId: number) { return itemId > 0; });
        var runtimeItems = await this.loadRowsFromItemsEndpoint(this._pagingRuntimeFilterFieldNames, runtimeItemIds);
        nextRows = this.mergeHydratedRows(nextRows, runtimeItems.rows);
      }
      nextRows = this.filterRenderableRows(nextRows, this.state.fields);
      var existingIds: { [itemId: number]: boolean } = {};
      this.state.rows.forEach((row: any) => { existingIds[this.getRowItemId(row)] = true; });
      var uniqueRows = nextRows.filter((row: any) => !existingIds[this.getRowItemId(row)]);
      var nextAttachmentCounts: { [itemId: number]: number } = {};
      var hasAttachments = this.state.fields.some(function(field: IListFieldDefinition) { return String(field.TypeAsString || '') === 'Attachments'; });
      if (hasAttachments) {
        nextAttachmentCounts = await this.loadAttachmentCounts(uniqueRows.map((row: any) => this.getRowItemId(row)));
      }
      var nextPageHref = extracted.nextHref === this.state.nextPageHref && uniqueRows.length === 0 ? '' : extracted.nextHref;
      await new Promise<boolean>((resolve) => this.setState({
        rows: this.state.rows.concat(uniqueRows),
        attachmentCountsByItemId: { ...this.state.attachmentCountsByItemId, ...nextAttachmentCounts },
        nextPageHref: nextPageHref,
        loadingMore: false
      }, () => resolve(true)));
      return uniqueRows.length > 0 || !!nextPageHref;
    } catch (error) {
      this.logDiagnostic('Loading next batch failed: ' + (error && error.message ? error.message : String(error)));
      this.setState({ loadingMore: false });
      return false;
    }
  }

  private loadAllRemainingRows(): void {
    if (this.state.loadingMore || !this.state.nextPageHref) { return; }
    this.loadNextBatch().then((loaded) => {
      if (loaded && this.state.nextPageHref) {
        this.loadAllRemainingRows();
      }
    });
  }

  private goToNextPage(currentPage: number, pageCount: number): void {
    if (currentPage < pageCount - 1) {
      var nextPage = currentPage + 1;
      this.setState({ currentPage: nextPage }, () => {
        if (this.state.nextPageHref && nextPage >= pageCount - 2) {
          this.loadNextBatch();
        }
      });
      return;
    }
    if (this.state.nextPageHref && !this.state.loadingMore) {
      this.loadNextBatch().then((loaded) => {
        if (loaded) {
          this.setState({ currentPage: currentPage + 1 });
        }
      });
    }
  }

  private getRowItemId(row: any): number {
    return toPositiveInt(row.ID || row.Id || row.id);
  }

  private selectRow(row: any): void {
    var itemId = this.getRowItemId(row);
    this.setState({ selectedItemId: itemId, selectedMode: 'view', navigationError: '' });
    this.logDiagnostic('Row selected. itemId=' + String(itemId));
    this.props.onSelectionChange(itemId, 'view');
  }

  private navigateToTarget(): void {
    try {
      if (!this.props.onNavigateToTarget) { throw new Error(strings.RuntimeNavigationFailed); }
      this.props.onNavigateToTarget();
      this.setState({ navigationError: '' });
    } catch (error) {
      console.error('[ListControl] Unable to navigate to the configured target.', error);
      this.setState({ navigationError: error && error.message ? error.message : strings.RuntimeNavigationFailed });
    }
  }

  private renderNavigationCell(isSelected: boolean): JSX.Element {
    return (
      <td className="lc-navigation-cell">
        <button type="button" className={this.getCommandButtonClass('lc-navigation-button')}
          style={{ visibility: isSelected ? 'visible' : 'hidden' }}
          disabled={!isSelected} tabIndex={isSelected ? 0 : -1} aria-hidden={!isSelected}
          title={strings.RuntimeGoToDetails} aria-label={strings.RuntimeGoToDetails}
          onClick={(event) => {
            event.stopPropagation();
            if (!isSelected) { return; }
            this.navigateToTarget();
          }}>{this.renderCommandContent('Forward', strings.RuntimeGoToDetails)}</button>
        {isSelected && !!this.state.navigationError && <div className="lc-navigation-error" role="alert">{this.state.navigationError}</div>}
      </td>
    );
  }

  private async deleteSelected(): Promise<void> {
    if (this.state.selectedItemId <= 0) {
      return;
    }

    if (typeof window !== 'undefined' && !window.confirm(strings.RuntimeDeleteConfirm)) {
      return;
    }

    this.logDiagnostic('Deleting item. itemId=' + String(this.state.selectedItemId));
    var deletedItemId = this.state.selectedItemId;
    this.setState({ deleting: true, error: null });

    try {
      var endpoint = this.getWebUrl() + "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName) + "')/items(" + this.state.selectedItemId + ")";
      var response = await this.props.context.spHttpClient.post(
        endpoint,
        SPHttpClient.configurations.v1,
        {
          headers: {
            'IF-MATCH': '*',
            'X-HTTP-Method': 'DELETE'
          }
        }
      );

      if (!response.ok) {
        throw new Error(strings.RuntimeDeleteFailed);
      }

      var automationResult = await publishOperation(window, document, {
        operation: 'delete',
        itemId: deletedItemId,
        siteUrl: this.getWebUrl(),
        listName: this.props.listName,
        sourceControl: 'ListControl',
        sourceInstanceId: this.props.context.instanceId
      });
      this.setState({ selectedItemId: 0, selectedMode: 'view', deleting: false });
      this.props.onSelectionChange(0, 'view');
      this.logDiagnostic('Item deleted successfully. itemId=' + String(this.state.selectedItemId));
      await this.loadRows();
      if (automationResult.errors.length > 0) {
        this.setState({ error: strings.RuntimeAutomationDeleteFailed.replace('{0}', automationResult.errors.join(' ')) });
      }
    } catch (error) {
      var deleteError: any = error as any;
      this.setState({
        deleting: false,
        error: deleteError && deleteError.message ? deleteError.message : strings.RuntimeDeleteFailed
      });
      this.logDiagnostic('Delete failed: ' + (deleteError && deleteError.message ? deleteError.message : String(deleteError)));
    }
  }

  private logDiagnostic(message: string): void {
    if (this.props.enableDiagnostics === false) {
      return;
    }

    console.log('[ListControl] ' + message);
  }

  private resolveAttachmentUrl(serverRelativeUrl: string): string {
    var url = String(serverRelativeUrl || '');
    if (/^https?:\/\//i.test(url)) { return url; }
    if (url.charAt(0) === '/' && typeof window !== 'undefined') {
      return window.location.protocol + '//' + window.location.host + url;
    }
    return url;
  }

  private canPreviewAttachment(fileName: string): boolean {
    return /\.(bmp|gif|jpe?g|pdf|png|txt|webp)$/i.test(String(fileName || ''));
  }

  private async loadAttachments(itemId: number): Promise<IAttachmentInfo[]> {
    var endpoint = this.getWebUrl() + "/_api/web/lists/getByTitle('" + escapeODataText(this.props.listName)
      + "')/items(" + String(itemId) + ")?$select=AttachmentFiles&$expand=AttachmentFiles";
    var response = await this.getJsonWithFallback(endpoint);
    if (!response.ok) { throw new Error(strings.RuntimeAttachmentsLoadFailed); }
    var data = await response.json();
    var item = data && data.d ? data.d : data;
    var files = toArray(item && item.AttachmentFiles);
    return files.map(function(file: any): IAttachmentInfo {
      var path = file && file.ServerRelativePath && file.ServerRelativePath.DecodedUrl;
      return {
        fileName: String(file && (file.FileName || file.Name) || ''),
        serverRelativeUrl: String(file && (file.ServerRelativeUrl || path) || '')
      };
    }).filter(function(file: IAttachmentInfo) { return !!file.fileName && !!file.serverRelativeUrl; });
  }

  private async openAttachmentDialog(row: any): Promise<void> {
    var itemId = this.getRowItemId(row);
    if (itemId <= 0) { return; }
    this.setState({
      attachmentDialogOpen: true,
      attachmentDialogFiles: [],
      attachmentDialogLoading: true,
      attachmentDialogError: '',
      attachmentPreviewUrl: '',
      attachmentPreviewName: ''
    });
    try {
      var files = await this.loadAttachments(itemId);
      this.setState({ attachmentDialogFiles: files, attachmentDialogLoading: false });
    } catch (error) {
      var attachmentError: any = error as any;
      this.setState({
        attachmentDialogLoading: false,
        attachmentDialogError: attachmentError && attachmentError.message ? attachmentError.message : strings.RuntimeAttachmentsLoadFailed
      });
    }
  }

  private closeAttachmentDialog(): void {
    this.setState({
      attachmentDialogOpen: false,
      attachmentDialogFiles: [],
      attachmentDialogLoading: false,
      attachmentDialogError: '',
      attachmentPreviewUrl: '',
      attachmentPreviewName: ''
    });
  }

  private renderAttachmentDialog(): React.ReactNode {
    if (!this.state.attachmentDialogOpen) { return null; }
    return (
      <div className="gc-attachment-overlay" role="presentation" onClick={() => this.closeAttachmentDialog()} onKeyDown={(ev) => {
        if (ev.key === 'Escape') { this.closeAttachmentDialog(); }
      }}>
        <div className="gc-attachment-dialog" role="dialog" aria-modal="true" aria-label={strings.RuntimeAttachmentsTitle} onClick={(ev) => ev.stopPropagation()}>
          <div className="gc-attachment-header">
            <div className="gc-attachment-title">{strings.RuntimeAttachmentsTitle}</div>
            <button type="button" className="gc-attachment-close" title={strings.RuntimeAttachmentsClose} aria-label={strings.RuntimeAttachmentsClose} onClick={() => this.closeAttachmentDialog()}>
              <i className="ms-Icon ms-Icon--Cancel" aria-hidden="true"></i>
            </button>
          </div>
          <div className="gc-attachment-content">
            <div className="gc-attachment-list">
              {this.state.attachmentDialogLoading && <div className="gc-attachment-status">{strings.RuntimeLoading}</div>}
              {!!this.state.attachmentDialogError && <div className="gc-attachment-status gc-attachment-error">{this.state.attachmentDialogError}</div>}
              {!this.state.attachmentDialogLoading && !this.state.attachmentDialogError && this.state.attachmentDialogFiles.length === 0 && <div className="gc-attachment-status">{strings.RuntimeAttachmentsEmpty}</div>}
              {this.state.attachmentDialogFiles.map((file, index) => {
                var fileUrl = this.resolveAttachmentUrl(file.serverRelativeUrl);
                return (
                  <div className="gc-attachment-item" key={file.fileName + '-' + String(index)}>
                    <button type="button" className="gc-attachment-preview-button" title={strings.RuntimeAttachmentsPreview} onClick={() => this.setState({ attachmentPreviewUrl: this.canPreviewAttachment(file.fileName) ? fileUrl : '', attachmentPreviewName: file.fileName })}>
                      <i className="ms-Icon ms-Icon--Attach" aria-hidden="true"></i><span>{file.fileName}</span>
                    </button>
                    <a href={fileUrl} target="_blank" rel="noopener noreferrer">{strings.RuntimeAttachmentsOpen}</a>
                  </div>
                );
              })}
            </div>
            <div className="gc-attachment-preview">
              {this.state.attachmentPreviewUrl
                ? <iframe sandbox="" src={this.state.attachmentPreviewUrl} title={this.state.attachmentPreviewName}></iframe>
                : <div className="gc-attachment-status">{this.state.attachmentPreviewName ? strings.RuntimeAttachmentsPreviewUnavailable : strings.RuntimeAttachmentsSelect}</div>}
            </div>
          </div>
        </div>
      </div>
    );
  }

  private getCellMarkup(row: any, field: IListFieldDefinition): { __html: string } | null {
    var value = this.getRowFieldValue(row, field);

    if (value === undefined || value === null || value === '') {
      return null;
    }

    var text = this.formatDateCellValue(value, field, row);
    if (text.indexOf('<') >= 0 && text.indexOf('>') >= 0) {
      return { __html: text };
    }

    return { __html: text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;') };
  }

  private isTitleField(field: IListFieldDefinition): boolean {
    var fieldName = String(field.RealFieldName || field.Name || '').toLowerCase();
    var displayName = String(field.DisplayName || '').toLowerCase();

    // RenderListDataAsStream often returns link-capable title/name aliases.
    return fieldName === 'title'
      || fieldName === 'linktitle'
      || fieldName === 'linktitlenomenu'
      || fieldName === 'linkfilename'
      || fieldName === 'linkfilename2'
      || fieldName === 'fileleafref'
      || displayName === 'title'
      || displayName === 'name';
  }

  private getCellPlainText(row: any, field: IListFieldDefinition): string {
    var value = this.getRowFieldValue(row, field);

    if (value === undefined || value === null || value === '') {
      return '';
    }

    if (String(field.TypeAsString || '') === 'Attachments') {
      return String(this.getAttachmentCountForRow(row, value));
    }

    return this.stringifyCellValue(value).replace(/<[^>]*>/g, '').trim();
  }

  private getAttachmentCountForRow(row: any, rawAttachmentsValue: any): number {
    var itemId = row ? this.getRowItemId(row) : 0;
    var knownCount = this.state.attachmentCountsByItemId[itemId];
    if (knownCount !== undefined) {
      return knownCount;
    }
    // Fall back to the boolean-only presence indicator if the exact count hasn't loaded yet.
    return rawAttachmentsValue === true ? 1 : 0;
  }

  private getItemLinkUrl(row: any): string {
    if (this.isLibraryBrowsing()) { return documentUrl(this.getWebUrl(), row.FileRef); }
    var itemId = this.getRowItemId(row);
    var targetPageUrl = String(this.props.linkTargetPageUrl || '').trim();
    var targetIdParam = String(this.props.linkTargetIdParam || 'itemid').trim() || 'itemid';

    if (targetPageUrl && itemId > 0) {
      var normalizedTargetUrl = targetPageUrl;
      if (!/^https?:\/\//i.test(normalizedTargetUrl)) {
        normalizedTargetUrl = normalizedTargetUrl.charAt(0) === '/'
          ? this.getWebUrl() + normalizedTargetUrl
          : this.getWebUrl() + '/' + normalizedTargetUrl;
      }

      var embeddedPageUrl = resolveEmbeddedPageUrl(normalizedTargetUrl);
      if (embeddedPageUrl) {
        if (/^https?:\/\//i.test(embeddedPageUrl)) {
          normalizedTargetUrl = embeddedPageUrl;
        } else if (embeddedPageUrl.charAt(0) === '/') {
          normalizedTargetUrl = this.getWebUrl() + embeddedPageUrl;
        } else {
          normalizedTargetUrl = this.getWebUrl() + '/' + embeddedPageUrl;
        }
      }

      if (isWorkbenchUrl(normalizedTargetUrl) || isSharePointWrapperUrl(normalizedTargetUrl)) {
        var sourceUrl = resolveEmbeddedPageUrl(normalizedTargetUrl);
        if (sourceUrl && !isWorkbenchUrl(sourceUrl) && !isSharePointWrapperUrl(sourceUrl)) {
          normalizedTargetUrl = sourceUrl;
        } else if (typeof window !== 'undefined' && window.location && !isWorkbenchUrl(window.location.pathname)) {
          normalizedTargetUrl = window.location.protocol + '//' + window.location.host + stripQueryAndHash(window.location.pathname);
        } else {
          normalizedTargetUrl = '';
        }
      }

      if (normalizedTargetUrl) {
        var targetUrlWithItem = appendQueryParam(normalizedTargetUrl, targetIdParam, String(itemId));
        if (this.props.includeReturnUrlParam === true && typeof window !== 'undefined' && window.location && window.location.href) {
          return appendQueryParam(targetUrlWithItem, 'return', window.location.href);
        }
        return targetUrlWithItem;
      }
    }

    var fileRef = String(row.FileRef || '').trim();

    if (fileRef) {
      if (/^https?:\/\//i.test(fileRef)) {
        return documentUrl(this.getWebUrl(), fileRef);
      }

      // List item pseudo files usually end with _.000; avoid those and use form URL instead.
      if (fileRef.charAt(0) === '/' && !/\/\d+_\.000$/i.test(fileRef)) {
        return documentUrl(this.getWebUrl(), fileRef);
      }
    }

    if (fileRef && !/\/\d+_\.000$/i.test(fileRef)) { return ''; }
    if (itemId > 0) {
      return this.getWebUrl() + '/Lists/' + encodeURIComponent(this.props.listName) + '/DispForm.aspx?ID=' + itemId;
    }

    return '';
  }

  private getFieldKey(field: IListFieldDefinition): string {
    return String(field.Name || field.RealFieldName || '').trim();
  }

  private getFilterOperatorOptions(field?: IListFieldDefinition): Array<{ key: FilterOperator; label: string }> {
    var allOptions: Array<{ key: FilterOperator; label: string }> = [
      { key: 'eq', label: strings.RuntimeFilterOperatorEquals },
      { key: 'ne', label: strings.RuntimeFilterOperatorNotEquals },
      { key: 'contains', label: strings.RuntimeFilterOperatorContains },
      { key: 'notcontains', label: strings.RuntimeFilterOperatorNotContains },
      { key: 'startswith', label: strings.RuntimeFilterOperatorStartsWith },
      { key: 'endswith', label: strings.RuntimeFilterOperatorEndsWith },
      { key: 'gt', label: strings.RuntimeFilterOperatorGreaterThan },
      { key: 'ge', label: strings.RuntimeFilterOperatorGreaterThanOrEqual },
      { key: 'lt', label: strings.RuntimeFilterOperatorLessThan },
      { key: 'le', label: strings.RuntimeFilterOperatorLessThanOrEqual }
    ];
    var fieldType = String(field && field.TypeAsString || '').toLowerCase();
    if (fieldType === 'boolean' || fieldType === 'choice' || fieldType === 'multichoice'
      || fieldType === 'lookup' || fieldType === 'lookupmulti'
      || fieldType === 'user' || fieldType === 'usermulti') {
      return allOptions.filter(function(option) { return option.key === 'eq' || option.key === 'ne'; });
    }
    if (fieldType === 'number' || fieldType === 'currency' || fieldType === 'integer' || fieldType === 'counter') {
      return allOptions.filter(function(option) {
        return option.key === 'eq' || option.key === 'ne' || option.key === 'gt'
          || option.key === 'ge' || option.key === 'lt' || option.key === 'le';
      });
    }
    return allOptions;
  }

  private getStaticFilterOptions(field: IListFieldDefinition): IFilterOption[] {
    var fieldType = String(field.TypeAsString || '').toLowerCase();
    if (fieldType === 'boolean') {
      return [
        { value: strings.RuntimeBooleanYes, text: strings.RuntimeBooleanYes },
        { value: strings.RuntimeBooleanNo, text: strings.RuntimeBooleanNo }
      ];
    }
    if (fieldType === 'choice' || fieldType === 'multichoice') {
      return (field.Choices || []).map(function(choice: string) {
        return { value: choice, text: choice };
      });
    }
    return [];
  }

  private isLookupFilterField(field: IListFieldDefinition): boolean {
    var fieldType = String(field.TypeAsString || '').toLowerCase();
    return fieldType === 'lookup' || fieldType === 'lookupmulti' || fieldType === 'user' || fieldType === 'usermulti';
  }

  private isMultiSelectFilterField(field: IListFieldDefinition): boolean {
    var fieldType = String(field.TypeAsString || '').toLowerCase();
    return fieldType === 'choice' || fieldType === 'multichoice' || fieldType === 'lookup' || fieldType === 'lookupmulti';
  }

  private toggleFilterValue(value: string, checked: boolean): void {
    this.setState((state) => ({
      draftFilterValues: state.draftFilterValues.filter(function(selected) { return selected !== value; }).concat(checked ? [value] : [])
    }));
  }

  private getActiveFilterOptions(): IFilterOption[] {
    var options = this.state.activeFilterOptions.slice(0);
    this.state.draftFilterValues.forEach(function(value) {
      if (!options.some(function(option) { return option.value === value; })) {
        options.push({ value: value, text: value });
      }
    });
    return options;
  }

  private async loadFilterOptions(field: IListFieldDefinition): Promise<IFilterOption[]> {
    var fieldType = String(field.TypeAsString || '').toLowerCase();
    var endpoint = '';
    if (fieldType === 'user' || fieldType === 'usermulti') {
      endpoint = this.getWebUrl() + '/_api/web/siteusers?$select=Id,Title,Email,PrincipalType&$top=5000';
    } else if ((fieldType === 'lookup' || fieldType === 'lookupmulti') && field.LookupList) {
      var lookupField = /^[A-Za-z0-9_]+$/.test(String(field.LookupField || '')) ? String(field.LookupField) : 'Title';
      var lookupListSegment = /^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$/.test(field.LookupList)
        ? "lists(guid'" + field.LookupList + "')"
        : "lists/getByTitle('" + escapeODataText(field.LookupList) + "')";
      endpoint = this.getWebUrl() + '/_api/web/' + lookupListSegment + '/items?$select='
        + encodeURIComponent('Id,' + lookupField) + '&$top=5000';
    }
    if (!endpoint) {
      throw new Error(strings.RuntimeFilterOptionsLoadFailed);
    }
    var items: any[] = [];
    while (endpoint) {
      var response = await this.getJsonWithFallback(endpoint);
      if (!response.ok) {
        throw new Error(strings.RuntimeFilterOptionsLoadFailed + ' HTTP ' + String(response.status) + ' ' + String(response.statusText || ''));
      }
      var data = await response.json();
      var page = toArray(data.value);
      if (page.length === 0) {
        page = toArray(data && data.d && data.d.results);
      }
      items = items.concat(page);
      endpoint = String(data['@odata.nextLink'] || data['odata.nextLink'] || (data.d && data.d.__next) || '');
    }
    var lookupValueField = /^[A-Za-z0-9_]+$/.test(String(field.LookupField || '')) ? String(field.LookupField) : 'Title';
    return items.filter(function(item: any) {
      if (!item || !String(item.Id || '').trim()) { return false; }
      if (fieldType !== 'user' && fieldType !== 'usermulti') { return true; }
      return parseInt(String(item.PrincipalType || '0'), 10) > 0;
    }).map(function(item: any) {
      return {
        value: String(item.Id),
        text: String(item[lookupValueField] || item.Title || item.Email || item.Id)
      };
    }).sort(function(left: IFilterOption, right: IFilterOption) {
      return left.text.localeCompare(right.text);
    });
  }

  private toggleSort(field: IListFieldDefinition): void {
    var fieldKey = this.getFieldKey(field);
    if (!fieldKey) {
      return;
    }

    var nextDirection: 'asc' | 'desc' | '' = 'asc';
    if (this.state.sortFieldName === fieldKey && this.state.sortDirection === 'asc') {
      nextDirection = 'desc';
    } else if (this.state.sortFieldName === fieldKey && this.state.sortDirection === 'desc') {
      nextDirection = '';
    }

    this.setState({
      sortFieldName: nextDirection ? fieldKey : '',
      sortDirection: nextDirection,
      currentPage: 0
    });
  }

  private openFilter(field: IListFieldDefinition, anchorElement: HTMLElement): void {
    var fieldKey = this.getFieldKey(field);
    if (!fieldKey) {
      return;
    }

    this._filterAnchorEl = anchorElement;
    var popoverStyle = this.getFilterPopoverStyle(anchorElement);
    var existing = this.state.columnFilters[fieldKey];
    var requestId = ++this._filterOptionsRequestId;
    var isMultiSelect = this.isMultiSelectFilterField(field);
    var existingValues = existing ? (Array.isArray(existing.value) ? existing.value : [existing.value]) : [];
    var fieldType = String(field.TypeAsString || '').toLowerCase();
    var isDateField = fieldType === 'datetime';
    var compareDateOnly = isDateField && (field.DisplayFormat === 0 || !existing || existing.compareDateOnly !== false);
    var optionField = this.isLookupFilterField(field) || fieldType === 'choice'
      || fieldType === 'multichoice' || fieldType === 'boolean';
    var defaultOperator: FilterOperator = optionField || fieldType === 'number' || fieldType === 'currency'
      || fieldType === 'integer' || fieldType === 'counter' ? 'eq' : 'contains';
    var operatorOptions = this.getFilterOperatorOptions(field);
    var existingOperatorIsValid = !!existing && operatorOptions.some(function(option) {
      return option.key === existing.operator;
    });
    this.setState({
      activeFilterFieldName: fieldKey,
      filterPopoverStyle: popoverStyle,
      activeFilterIsDate: isDateField,
      activeFilterIsMultiSelect: isMultiSelect,
      activeFilterCompareDateOnly: compareDateOnly,
      activeFilterFieldType: fieldType,
      activeFilterOptions: this.getStaticFilterOptions(field),
      activeFilterOptionsLoading: this.isLookupFilterField(field),
      activeFilterOptionsError: '',
      draftFilterOperator: isDateField ? 'eq' : (existingOperatorIsValid ? existing.operator : defaultOperator),
      draftFilterValue: existing && !isMultiSelect ? existing.value : '',
      draftFilterValues: isMultiSelect ? existingValues.map(function(value) { return String(value); }).filter(function(value) { return !!value.trim(); }) : [],
      draftFilterEndValue: existing ? String(existing.endValue || '') : '',
      datePickerTarget: '',
      datePickerMonth: ''
    });
    if (this.isLookupFilterField(field)) {
      this.loadFilterOptions(field).then((options: IFilterOption[]) => {
        if (this.state.activeFilterFieldName !== fieldKey || this._filterOptionsRequestId !== requestId) { return; }
        this.setState({ activeFilterOptions: options, activeFilterOptionsLoading: false, activeFilterOptionsError: '' });
      }).catch((error: any) => {
        if (this.state.activeFilterFieldName !== fieldKey || this._filterOptionsRequestId !== requestId) { return; }
        var message = error && error.message ? error.message : strings.RuntimeFilterOptionsLoadFailed;
        console.error('[ListControl] Filter options failed for ' + fieldKey + '.', error);
        this.setState({ activeFilterOptions: [], activeFilterOptionsLoading: false, activeFilterOptionsError: message });
      });
    }
  }

  private getFilterPopoverStyle(anchorElement: HTMLElement): any {
    var anchorRect = anchorElement.getBoundingClientRect();
    var viewportWidth = document.documentElement.clientWidth || window.innerWidth;
    var viewportHeight = document.documentElement.clientHeight || window.innerHeight;
    var popoverWidth = 220;
    var estimatedPopoverHeight = 190;
    var viewportMargin = 8;
    var popoverGap = 6;
    var left = anchorRect.right - popoverWidth;
    left = Math.max(viewportMargin, Math.min(left, viewportWidth - popoverWidth - viewportMargin));
    var availableBelow = viewportHeight - anchorRect.bottom - popoverGap - viewportMargin;
    var availableAbove = anchorRect.top - popoverGap - viewportMargin;
    var popoverStyle: any = {
      left: left,
      right: 'auto'
    };

    if (availableBelow < estimatedPopoverHeight && availableAbove > availableBelow) {
      popoverStyle.top = 'auto';
      popoverStyle.bottom = viewportHeight - anchorRect.top + popoverGap;
      popoverStyle.maxHeight = Math.max(120, availableAbove);
    } else {
      popoverStyle.top = anchorRect.bottom + popoverGap;
      popoverStyle.bottom = 'auto';
      popoverStyle.maxHeight = Math.max(120, availableBelow);
    }

    return popoverStyle;
  }

  private updateActiveFilterPosition(): void {
    if (!this.state.activeFilterFieldName || !this._filterAnchorEl || !document.body.contains(this._filterAnchorEl)) { return; }
    var nextStyle = this.getFilterPopoverStyle(this._filterAnchorEl);
    var currentStyle = this.state.filterPopoverStyle || {};
    if (nextStyle.left !== currentStyle.left || nextStyle.top !== currentStyle.top
      || nextStyle.bottom !== currentStyle.bottom || nextStyle.maxHeight !== currentStyle.maxHeight) {
      this.setState({ filterPopoverStyle: nextStyle });
    }
  }

  private closeFilter(): void {
    this._filterAnchorEl = undefined;
    this.setState({ activeFilterFieldName: '', datePickerTarget: '' });
  }

  private getIsoDate(date: Date): string {
    var month = String(date.getMonth() + 1);
    var day = String(date.getDate());
    return String(date.getFullYear()) + '-' + (month.length < 2 ? '0' + month : month) + '-' + (day.length < 2 ? '0' + day : day);
  }

  private changeDateFilterMode(includeTime: boolean): void {
    var normalize = (value: string): string => {
      var date = String(value || '').substring(0, 10);
      return date ? date + (includeTime ? 'T00:00' : '') : '';
    };
    this.setState({
      activeFilterCompareDateOnly: !includeTime,
      draftFilterValue: normalize(this.state.draftFilterValue),
      draftFilterEndValue: normalize(this.state.draftFilterEndValue),
      datePickerTarget: ''
    });
  }

  private toggleDatePicker(target: 'start' | 'end'): void {
    if (this.state.datePickerTarget === target) {
      this.setState({ datePickerTarget: '' });
      return;
    }

    var value = target === 'start' ? this.state.draftFilterValue : this.state.draftFilterEndValue;
    var month = /^\d{4}-\d{2}-\d{2}$/.test(value) ? value.substr(0, 7) : this.getIsoDate(new Date()).substr(0, 7);
    this.setState({ datePickerTarget: target, datePickerMonth: month });
  }

  private changeDatePickerMonth(offset: number): void {
    var parts = this.state.datePickerMonth.split('-');
    var monthDate = new Date(Number(parts[0]), Number(parts[1]) - 1 + offset, 1);
    this.setState({ datePickerMonth: this.getIsoDate(monthDate).substr(0, 7) });
  }

  private selectFilterDate(value: string): void {
    if (this.state.datePickerTarget === 'end') {
      this.setState({ draftFilterEndValue: value, datePickerTarget: '' });
    } else {
      this.setState({ draftFilterValue: value, datePickerTarget: '' });
    }
  }

  private renderDatePicker(): React.ReactNode {
    if (!this.state.datePickerTarget || !/^\d{4}-\d{2}$/.test(this.state.datePickerMonth)) {
      return null;
    }

    var parts = this.state.datePickerMonth.split('-');
    var year = Number(parts[0]);
    var monthIndex = Number(parts[1]) - 1;
    var firstWeekday = new Date(year, monthIndex, 1).getDay();
    var dayCount = new Date(year, monthIndex + 1, 0).getDate();
    var selectedValue = this.state.datePickerTarget === 'start' ? this.state.draftFilterValue : this.state.draftFilterEndValue;
    var cells: React.ReactNode[] = [];
    var index: number;
    for (index = 0; index < firstWeekday; index += 1) {
      cells.push(<span key={'blank-' + index} className="lc-date-picker-blank" />);
    }
    for (index = 1; index <= dayCount; index += 1) {
      let dateValue = this.getIsoDate(new Date(year, monthIndex, index));
      let disabled = this.state.datePickerTarget === 'end' && !!this.state.draftFilterValue && dateValue < this.state.draftFilterValue;
      cells.push(
        <button key={dateValue} type="button" className={dateValue === selectedValue ? 'lc-date-picker-day lc-date-picker-selected' : 'lc-date-picker-day'} disabled={disabled} onClick={() => this.selectFilterDate(dateValue)}>
          {index}
        </button>
      );
    }

    return (
      <div className="lc-date-picker" role="dialog" aria-label="Choose date">
        <div className="lc-date-picker-header">
          <button type="button" className="gc-compact-icon-button" title="Previous month" aria-label="Previous month" onClick={() => this.changeDatePickerMonth(-1)}><i className="ms-Icon ms-Icon--ChevronLeft" aria-hidden="true"></i></button>
          <strong>{new Date(year, monthIndex, 1).toLocaleString(undefined, { month: 'long', year: 'numeric' })}</strong>
          <button type="button" className="gc-compact-icon-button" title="Next month" aria-label="Next month" onClick={() => this.changeDatePickerMonth(1)}><i className="ms-Icon ms-Icon--ChevronRight" aria-hidden="true"></i></button>
        </div>
        <div className="lc-date-picker-weekdays"><span>Su</span><span>Mo</span><span>Tu</span><span>We</span><span>Th</span><span>Fr</span><span>Sa</span></div>
        <div className="lc-date-picker-days">{cells}</div>
      </div>
    );
  }

  private applyActiveFilter(): void {
    var fieldKey = String(this.state.activeFilterFieldName || '');
    if (!fieldKey) {
      return;
    }
    if (this.state.activeFilterIsMultiSelect && (this.state.activeFilterOptionsLoading || this.state.activeFilterOptionsError)) {
      return;
    }

    var nextFilters: { [fieldName: string]: IColumnFilter } = {};
    var key: string;
    for (key in this.state.columnFilters) {
      if (Object.prototype.hasOwnProperty.call(this.state.columnFilters, key)) {
        nextFilters[key] = this.state.columnFilters[key];
      }
    }

    var value = String(this.state.draftFilterValue || '').trim();
    var endValue = String(this.state.draftFilterEndValue || '').trim();
    if (this.state.activeFilterIsMultiSelect) {
      if (this.state.draftFilterValues.length === 0) {
        delete nextFilters[fieldKey];
      } else {
        nextFilters[fieldKey] = { operator: this.state.draftFilterOperator, value: this.state.draftFilterValues.slice(0) };
      }
    } else if (!value) {
      delete nextFilters[fieldKey];
    } else if (this.state.activeFilterIsDate) {
      if (endValue && endValue < value) {
        var originalValue = value;
        value = endValue;
        endValue = originalValue;
      }
      nextFilters[fieldKey] = {
        operator: 'eq',
        value: value,
        endValue: endValue,
        compareDateOnly: this.state.activeFilterCompareDateOnly
      };
    } else {
      nextFilters[fieldKey] = {
        operator: this.state.draftFilterOperator,
        value: value
      };
    }

    this.setState({
      columnFilters: nextFilters,
      activeFilterFieldName: '',
      currentPage: 0
    });
  }

  private clearActiveFilter(): void {
    var fieldKey = String(this.state.activeFilterFieldName || '');
    if (!fieldKey) {
      return;
    }

    var nextFilters: { [fieldName: string]: IColumnFilter } = {};
    var key: string;
    for (key in this.state.columnFilters) {
      if (Object.prototype.hasOwnProperty.call(this.state.columnFilters, key) && key !== fieldKey) {
        nextFilters[key] = this.state.columnFilters[key];
      }
    }

    this.setState({
      columnFilters: nextFilters,
      draftFilterOperator: 'contains',
      draftFilterValue: '',
      draftFilterValues: [],
      draftFilterEndValue: '',
      activeFilterFieldName: '',
      currentPage: 0
    });
  }

  private compareComparableValues(leftValue: string, rightValue: string): number {
    var leftNumber = Number(leftValue);
    var rightNumber = Number(rightValue);
    if (!isNaN(leftNumber) && !isNaN(rightNumber)) {
      if (leftNumber > rightNumber) {
        return 1;
      }
      if (leftNumber < rightNumber) {
        return -1;
      }
      return 0;
    }

    var leftDate = Date.parse(leftValue);
    var rightDate = Date.parse(rightValue);
    if (!isNaN(leftDate) && !isNaN(rightDate)) {
      if (leftDate > rightDate) {
        return 1;
      }
      if (leftDate < rightDate) {
        return -1;
      }
      return 0;
    }

    var leftText = leftValue.toLowerCase();
    var rightText = rightValue.toLowerCase();
    if (leftText > rightText) {
      return 1;
    }
    if (leftText < rightText) {
      return -1;
    }
    return 0;
  }

  private rowMatchesFilter(row: any, field: IListFieldDefinition, filter: IColumnFilter): boolean {
    if (Array.isArray(filter.value)) {
      var values = filter.value.filter(function(value: any) { return value !== undefined && value !== null && String(value).trim() !== ''; });
      if (values.length === 0) { return true; }
      var isNegative = filter.operator === 'ne' || filter.operator === 'notcontains';
      var scalarOperator: FilterOperator = filter.operator === 'ne' ? 'eq' : (filter.operator === 'notcontains' ? 'contains' : filter.operator);
      var scalarMatches = values.map((value: any) => this.rowMatchesFilter(row, field, { operator: scalarOperator, value: value, compareDateOnly: filter.compareDateOnly }));
      return isNegative ? scalarMatches.every(function(matches: boolean) { return !matches; }) : scalarMatches.some(function(matches: boolean) { return matches; });
    }
    var query = String(filter.value || '').trim();
    var fieldType = String(field.TypeAsString || '').toLowerCase();
    var isReference = fieldType.indexOf('lookup') >= 0 || fieldType.indexOf('user') >= 0;
    var valueText = isReference && !/^\d+$/.test(query)
      ? this.getCellPlainText(row, field) : this.getFilterCellText(row, field);
    var candidate = String(valueText || '').trim();

    if (!query) {
      return true;
    }

    var normalizedCandidate = candidate.toLowerCase();
    var normalizedQuery = query.toLowerCase();
    var compareResult = this.compareComparableValues(candidate, query);
    var hasDiscreteValues = fieldType.indexOf('lookup') >= 0 || fieldType.indexOf('user') >= 0 || fieldType === 'multichoice';
    var choiceValues = fieldType === 'multichoice' ? toArray(this.getRowFieldValue(row, field)) : [];
    var lookupCandidates = hasDiscreteValues
      ? (choiceValues.length > 0 ? choiceValues : candidate.split(fieldType === 'multichoice' && candidate.indexOf(';#') >= 0 ? ';#' : ';'))
        .map(function(value) { return String(value).trim().toLowerCase(); }).filter(function(value) { return !!value; })
      : [];

    if (filter.compareDateOnly) {
      var candidateDate = new Date(candidate);
      if (isNaN(candidateDate.getTime())) {
        return false;
      }
      normalizedCandidate = /^\d{4}-\d{2}-\d{2}$/.test(candidate) ? candidate : formatLocalDate(candidateDate).toLowerCase();
      compareResult = this.compareComparableValues(normalizedCandidate, query);
      if (filter.endValue) {
        return normalizedCandidate >= normalizedQuery && normalizedCandidate <= String(filter.endValue).toLowerCase();
      }
    } else if (fieldType === 'datetime') {
      var candidateTime = Date.parse(candidate);
      var startTime = Date.parse(query);
      if (isNaN(candidateTime) || isNaN(startTime)) {
        return false;
      }
      if (filter.endValue) {
        var endTime = Date.parse(String(filter.endValue));
        return !isNaN(endTime) && candidateTime >= startTime && candidateTime <= endTime;
      }
      if (filter.operator === 'eq') { return candidateTime === startTime; }
      if (filter.operator === 'ne') { return candidateTime !== startTime; }
    } else if (['number', 'currency', 'integer', 'counter'].indexOf(fieldType) >= 0
      && candidate !== '' && !isNaN(Number(candidate)) && !isNaN(Number(query))) {
      if (filter.operator === 'eq') { return compareResult === 0; }
      if (filter.operator === 'ne') { return compareResult !== 0; }
    }

    switch (filter.operator) {
      case 'eq':
        return lookupCandidates.length > 0 ? lookupCandidates.indexOf(normalizedQuery) >= 0 : normalizedCandidate === normalizedQuery;
      case 'ne':
        return lookupCandidates.length > 0 ? lookupCandidates.indexOf(normalizedQuery) < 0 : normalizedCandidate !== normalizedQuery;
      case 'contains':
        return normalizedCandidate.indexOf(normalizedQuery) >= 0;
      case 'notcontains':
        return normalizedCandidate.indexOf(normalizedQuery) < 0;
      case 'startswith':
        return normalizedCandidate.indexOf(normalizedQuery) === 0;
      case 'endswith':
        return normalizedCandidate.lastIndexOf(normalizedQuery) === normalizedCandidate.length - normalizedQuery.length;
      case 'gt':
        return compareResult > 0;
      case 'ge':
        return compareResult >= 0;
      case 'lt':
        return compareResult < 0;
      case 'le':
        return compareResult <= 0;
      default:
        return true;
    }
  }

  private getFilterCellText(row: any, field: IListFieldDefinition): string {
    var fieldType = String(field.TypeAsString || '').toLowerCase();
    if (fieldType.indexOf('lookup') < 0 && fieldType.indexOf('user') < 0) {
      return this.getCellPlainText(row, field);
    }

    var rawValue = this.getRowFieldValue(row, field);
    var lookupIds: string[] = [];
    var collectLookupIds = function(value: any): void {
      if (value === undefined || value === null || value === '') {
        return;
      }
      if (Array.isArray(value)) {
        for (var valueIndex = 0; valueIndex < value.length; valueIndex += 1) {
          collectLookupIds(value[valueIndex]);
        }
        return;
      }
      if (typeof value === 'string') {
        var trimmedLookupValue = value.trim();
        if (trimmedLookupValue.charAt(0) === '{' || trimmedLookupValue.charAt(0) === '[') {
          var parsedLookupValue = tryParseObject(trimmedLookupValue);
          if (parsedLookupValue && typeof parsedLookupValue === 'object') {
            collectLookupIds(parsedLookupValue);
            return;
          }
        }
      }
      if (typeof value === 'object') {
        var lookupId = value.LookupId !== undefined ? value.LookupId
          : value.lookupId !== undefined ? value.lookupId
            : value.Id !== undefined ? value.Id
              : value.ID !== undefined ? value.ID : value.id;
        if (lookupId !== undefined && lookupId !== null && String(lookupId).trim()) {
          lookupIds.push(String(lookupId).trim());
        }
      }
    };
    collectLookupIds(rawValue);

    if (lookupIds.length === 0) {
      var lookupFieldNames = [String(field.RealFieldName || ''), String(field.Name || '')];
      for (var fieldIndex = 0; fieldIndex < lookupFieldNames.length; fieldIndex += 1) {
        var fieldName = lookupFieldNames[fieldIndex];
        if (!fieldName) {
          continue;
        }
        var companionValues = [row[fieldName + 'Id'], row[fieldName + '.lookupId']];
        for (var companionIndex = 0; companionIndex < companionValues.length; companionIndex += 1) {
          var companionValue = companionValues[companionIndex];
          if (Array.isArray(companionValue)) {
            for (var lookupIndex = 0; lookupIndex < companionValue.length; lookupIndex += 1) {
              lookupIds.push(String(companionValue[lookupIndex]).trim());
            }
          } else if (companionValue !== undefined && companionValue !== null && String(companionValue).trim()) {
            lookupIds.push(String(companionValue).trim());
          }
        }
      }
    }
    return lookupIds.length > 0 ? lookupIds.join('; ') : this.getCellPlainText(row, field);
  }

  private parsePresetFilterConditions(): IPresetFilterCondition[] {
    var sources = [
      String(this.props.filterJson || '').trim(),
      String(this.state.runtimeFilterJson || '').trim(),
      String(this.props.externalFilterJson || '').trim()
    ];
    var conditions: IPresetFilterCondition[] = [];
    for (var sourceIndex = 0; sourceIndex < sources.length; sourceIndex += 1) {
      var source = sources[sourceIndex];
      if (!source) {
        continue;
      }
      try {
        var parsed = JSON.parse(source);
        if (!Array.isArray(parsed)) {
          continue;
        }
      for (var i = 0; i < parsed.length; i += 1) {
        var item = parsed[i] || {};
        var field = String(item.field || '').trim();
        if (!field) {
          continue;
        }

        conditions.push({
          field: field,
          operator: normalizeFilterOperator(item.operator),
          logical: normalizeFilterLogical(item.logical),
          valueType: String(item.valueType || '').toLowerCase() === 'expression' ? 'expression' : (String(item.valueType || '').toLowerCase() === 'fieldvalue' ? 'fieldValue' : 'static'),
          value: item.value
        });
      }
      } catch (_parseError) {
        this.logDiagnostic('Preset filter JSON is invalid; skipping that preset filter source.');
      }
    }
    return conditions;
  }

  private resolveFieldByReference(fieldsByKey: { [key: string]: IListFieldDefinition }, fieldRef: string): IListFieldDefinition | undefined {
    var direct = fieldsByKey[fieldRef];
    if (direct) {
      return direct;
    }

    var normalizedRef = String(fieldRef || '').trim().toLowerCase();
    if (!normalizedRef) {
      return undefined;
    }

    var key: string;
    for (key in fieldsByKey) {
      if (!Object.prototype.hasOwnProperty.call(fieldsByKey, key)) {
        continue;
      }

      var candidate = fieldsByKey[key];
      if (!candidate) {
        continue;
      }

      var byName = String(candidate.Name || '').toLowerCase();
      var byRealName = String(candidate.RealFieldName || '').toLowerCase();
      var byDisplay = String(candidate.DisplayName || '').toLowerCase();
      if (normalizedRef === byName || normalizedRef === byRealName || normalizedRef === byDisplay) {
        return candidate;
      }
    }

    return undefined;
  }

  private rowMatchesPresetConditions(row: any, fieldsByKey: { [key: string]: IListFieldDefinition }, conditions: IPresetFilterCondition[]): boolean {
    if (conditions.length === 0) {
      return true;
    }

    var aggregate: boolean | null = null;

    for (var i = 0; i < conditions.length; i += 1) {
      var condition = conditions[i];
      var field = this.resolveFieldByReference(fieldsByKey, condition.field);
      if (!field) {
        continue;
      }

      var resolvedValue = this.resolvePresetFilterValue(condition, field);

      var matches = this.rowMatchesFilter(row, field, {
        operator: normalizeFilterOperator(condition.operator),
        value: resolvedValue.value,
        compareDateOnly: resolvedValue.compareDateOnly
      });

      if (aggregate === null) {
        aggregate = matches;
      } else if (normalizeFilterLogical(condition.logical) === 'or') {
        aggregate = aggregate || matches;
      } else {
        aggregate = aggregate && matches;
      }
    }

    return aggregate === null ? true : aggregate;
  }

  private resolvePresetFilterValue(condition: { value: any; valueType?: string }, field?: IListFieldDefinition, referenceTime?: number): { value: any; compareDateOnly: boolean } {
    var rawValue: any = Array.isArray(condition.value) ? condition.value : (condition.value === undefined || condition.value === null ? '' : String(condition.value).trim());
    if (String(condition.valueType || '').toLowerCase() !== 'expression') {
      return {
        value: rawValue,
        compareDateOnly: !!field && String(field.TypeAsString || '').toLowerCase() === 'datetime'
          && field.DisplayFormat === 0 && typeof rawValue === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(rawValue)
      };
    }

    var expression = rawValue.toLowerCase();
    var time = referenceTime === undefined ? this._filterReferenceTime : referenceTime;
    var pageContext = this.props.context && this.props.context.pageContext;
    var user = pageContext && pageContext.user;
    var legacyContext = pageContext && (pageContext as any).legacyPageContext;

    if (expression === 'today') {
      return { value: formatLocalDate(new Date(referenceTime !== undefined || this.isLibraryBrowsing() ? time : new Date().getTime())), compareDateOnly: true };
    }
    if (/^now(?:\(|$)/.test(expression)) {
      return { value: resolveNowExpression(expression, time), compareDateOnly: false };
    }

    var dateMatch = /^date\(\s*([+-]?\d+)\s*\)$/.exec(expression);
    if (dateMatch) {
      var dateValue = new Date(referenceTime !== undefined || this.isLibraryBrowsing() ? time : new Date().getTime());
      dateValue.setDate(dateValue.getDate() + parseInt(dateMatch[1], 10));
      return { value: formatLocalDate(dateValue), compareDateOnly: true };
    }

    if (expression === 'me.email') {
      return { value: String(user && user.email || ''), compareDateOnly: false };
    }
    if (expression === 'me.login') {
      return { value: String(user && user.loginName || ''), compareDateOnly: false };
    }
    if (expression === 'me.id') {
      return { value: String(legacyContext && legacyContext.userId || ''), compareDateOnly: false };
    }
    if (expression === 'me') {
      return { value: String(user && (user.displayName || user.loginName) || ''), compareDateOnly: false };
    }

    return { value: rawValue, compareDateOnly: false };
  }

  private getProcessedRows(sourceRows?: any[], sourceFields?: IListFieldDefinition[]): any[] {
    var useLibrarySnapshot = !sourceRows && this.isLibraryBrowsing() && !!this.state.libraryDocuments;
    var rows = (sourceRows || (useLibrarySnapshot ? this.state.libraryDocuments : this.state.rows)).slice(0);
    if (useLibrarySnapshot && this.state.libraryViewFlat && this.state.libraryRoot) {
      rows = folderDocuments(this.state.libraryFolder || this.state.libraryRoot, rows, true);
    }
    var fields = sourceFields || this.state.fields;
    var fieldsByKey: { [key: string]: IListFieldDefinition } = {};
    for (var i = 0; i < fields.length; i += 1) {
      var field = fields[i];
      var fieldKey = this.getFieldKey(field);
      if (fieldKey) {
        fieldsByKey[fieldKey] = field;
      }
    }

    var presetConditions = useLibrarySnapshot ? [] : this.parsePresetFilterConditions();
    if (presetConditions.length > 0) {
      rows = rows.filter((row: any) => {
        return this.rowMatchesPresetConditions(row, fieldsByKey, presetConditions);
      });
    }

    var filterKeys = useLibrarySnapshot ? [] : Object.keys(this.state.columnFilters || {});
    if (filterKeys.length > 0) {
      rows = rows.filter((row: any) => {
        for (var index = 0; index < filterKeys.length; index += 1) {
          var key = filterKeys[index];
          var filter = this.state.columnFilters[key];
          var field = fieldsByKey[key];
          if (!filter || !field) {
            continue;
          }
          if (!this.rowMatchesFilter(row, field, filter)) {
            return false;
          }
        }
        return true;
      });
    }

    if (this.state.sortFieldName && this.state.sortDirection) {
      var sortField = fieldsByKey[this.state.sortFieldName];
      if (sortField) {
        rows.sort((leftRow: any, rightRow: any) => {
          var left = this.getCellPlainText(leftRow, sortField);
          var right = this.getCellPlainText(rightRow, sortField);
          var comparison = this.compareComparableValues(left, right);
          return this.state.sortDirection === 'asc' ? comparison : (comparison * -1);
        });
      }
    }

    return rows;
  }

  private getGroupingConfig(): IListGroupingConfig {
    var json = String(this.props.groupingJson || '').trim();
    if (!json) { return { enabled: false, field1: '', field2: '', collapsedByDefault: false, showCount: true }; }
    try {
      var grouping = JSON.parse(json);
      var field1 = String(grouping && grouping.field1 || '');
      return {
        enabled: !!(grouping && grouping.enabled === true && field1),
        field1: field1,
        field2: grouping ? String(grouping.field2 || '') : '',
        collapsedByDefault: !!(grouping && grouping.collapsedByDefault === true),
        showCount: !grouping || grouping.showCount !== false
      };
    } catch (_error) {
      return { enabled: false, field1: '', field2: '', collapsedByDefault: false, showCount: true };
    }
  }

  private resolveFieldDefinitionByName(fieldName: string): IListFieldDefinition {
    var normalized = String(fieldName || '').toLowerCase();
    for (var i = 0; i < this.state.fields.length; i += 1) {
      var field = this.state.fields[i];
      if (String(field.RealFieldName || field.Name || '').toLowerCase() === normalized
        || String(field.Name || '').toLowerCase() === normalized) {
        return field;
      }
    }
    return { Name: fieldName, DisplayName: fieldName };
  }

  private getGroupValueText(row: any, fieldName: string): string {
    var field = this.resolveFieldDefinitionByName(fieldName);
    var text = this.getCellPlainText(row, field).trim();
    return text || strings.RuntimeGroupNoneValue;
  }

  private buildRowGroups(rows: any[], grouping: IListGroupingConfig): IListRowGroup[] {
    var groupsLevel1: IListRowGroup[] = [];
    var indexByKey1: { [key: string]: number } = {};

    for (var i = 0; i < rows.length; i += 1) {
      var row = rows[i];
      var value1 = this.getGroupValueText(row, grouping.field1);
      var key1 = value1.toLowerCase();
      var groupIndex1 = indexByKey1[key1];
      if (groupIndex1 === undefined) {
        groupIndex1 = groupsLevel1.length;
        indexByKey1[key1] = groupIndex1;
        groupsLevel1.push({ key: key1, label: value1, rows: [], subGroups: [] });
      }
      var group1 = groupsLevel1[groupIndex1];

      if (!grouping.field2) {
        group1.rows.push(row);
        continue;
      }

      var value2 = this.getGroupValueText(row, grouping.field2);
      var key2 = value2.toLowerCase();
      // Must explicitly reset to undefined each iteration: a bare "var subGroup;" without an
      // initializer is a no-op on repeat visits and would keep the previous row's match/creation.
      var subGroup: IListRowGroup | undefined = undefined;
      for (var s = 0; s < group1.subGroups.length; s += 1) {
        if (group1.subGroups[s].key === key2) { subGroup = group1.subGroups[s]; break; }
      }
      if (!subGroup) {
        subGroup = { key: key2, label: value2, rows: [], subGroups: [] };
        group1.subGroups.push(subGroup);
      }
      subGroup.rows.push(row);
    }

    return groupsLevel1;
  }

  private countGroupRows(group: IListRowGroup): number {
    if (group.subGroups.length === 0) {
      return group.rows.length;
    }
    var total = 0;
    for (var i = 0; i < group.subGroups.length; i += 1) {
      total += group.subGroups[i].rows.length;
    }
    return total;
  }

  private isGroupCollapsed(groupKey: string, collapsedByDefault: boolean): boolean {
    var override = this.state.collapsedGroupKeys[groupKey];
    return override !== undefined ? override : collapsedByDefault;
  }

  private toggleGroupCollapsed(groupKey: string, collapsedByDefault: boolean): void {
    var next = Object.assign({}, this.state.collapsedGroupKeys);
    next[groupKey] = !this.isGroupCollapsed(groupKey, collapsedByDefault);
    this.setState({ collapsedGroupKeys: next });
  }

  private parseConditionalStyleRules(): IConditionalStyleRule[] {
    var source = String(this.props.conditionalStyleJson || '').trim();
    if (!source) {
      return [];
    }

    try {
      var parsed = JSON.parse(source);
      if (!Array.isArray(parsed)) {
        return [];
      }

      var groupedRules: { [ruleKey: string]: IConditionalStyleRule } = {};
      var orderedRuleKeys: string[] = [];

      for (var i = 0; i < parsed.length; i += 1) {
        var item = parsed[i] || {};
        var ruleKey = toCssString(item.rule || item.ruleName || 'rule-' + String(i + 1));
        if (!ruleKey) {
          ruleKey = 'rule-' + String(i + 1);
        }

        var scope: ConditionalScope = String(item.scope || 'row').trim().toLowerCase() === 'column' ? 'column' : 'row';
        var applyField = toCssString(item.applyField);
        var conditionField = toCssString(item.conditionField || item.field);
        if (!conditionField) {
          continue;
        }

        var conditionOperator = normalizeFilterOperator(item.operator || item.conditionOperator);
        var conditionLogical = normalizeFilterLogical(item.logical || item.conditionLogical) as 'and' | 'or';
        var conditionValue = toCssString(item.value || item.conditionValue);

        var styleDefinition: IConditionalStyleDefinition = {
          backgroundColor: toCssString(item.backgroundColor || (item.style && item.style.backgroundColor) || ''),
          color: toCssString(item.color || item.foregroundColor || (item.style && item.style.color) || ''),
          borderColor: toCssString(item.borderColor || (item.style && item.style.borderColor) || ''),
          borderStyle: toCssString(item.borderStyle || (item.style && item.style.borderStyle) || ''),
          borderWidth: toCssString(item.borderWidth !== undefined ? item.borderWidth : (item.style && item.style.borderWidth)),
          borderRadius: toCssString(item.borderRadius !== undefined ? item.borderRadius : (item.style && item.style.borderRadius)),
          fontFamily: toCssString(item.fontFamily || (item.style && item.style.fontFamily) || ''),
          fontSize: toCssString(item.fontSize || (item.style && item.style.fontSize) || ''),
          fontStyle: toCssString(item.fontStyle || (item.style && item.style.fontStyle) || ''),
          fontWeight: toCssString(item.fontWeight || (item.style && item.style.fontWeight) || ''),
          textAlign: toCssString(item.textAlign || (item.style && item.style.textAlign) || '')
        };

        if (!groupedRules[ruleKey]) {
          groupedRules[ruleKey] = {
            key: ruleKey,
            scope: scope,
            applyField: applyField,
            enabled: item.enabled !== false,
            priority: toPriorityNumber(item.priority, 100),
            sourceOrder: i,
            style: styleDefinition,
            conditions: []
          };
          orderedRuleKeys.push(ruleKey);
        }

        groupedRules[ruleKey].scope = scope;
        groupedRules[ruleKey].applyField = applyField;
        groupedRules[ruleKey].enabled = item.enabled !== false;
        groupedRules[ruleKey].priority = toPriorityNumber(item.priority, groupedRules[ruleKey].priority);
        groupedRules[ruleKey].style = styleDefinition;
        groupedRules[ruleKey].conditions.push({
          field: conditionField,
          operator: conditionOperator,
          logical: conditionLogical,
          valueType: String(item.valueType || '').toLowerCase() === 'expression' ? 'expression' : 'static',
          value: conditionValue
        });
      }

      return orderedRuleKeys
        .map((ruleKey) => groupedRules[ruleKey])
        .filter((rule) => !!rule && rule.conditions.length > 0)
        .sort(function(leftRule: IConditionalStyleRule, rightRule: IConditionalStyleRule) {
          if (leftRule.priority !== rightRule.priority) {
            return leftRule.priority - rightRule.priority;
          }

          return leftRule.sourceOrder - rightRule.sourceOrder;
        });
    } catch (_parseError) {
      this.logDiagnostic('Conditional style JSON is invalid; skipping conditional styles.');
      return [];
    }
  }

  private toReactCssStyle(styleDefinition: IConditionalStyleDefinition): React.CSSProperties {
    var style: React.CSSProperties = {};
    var backgroundColor = toCssString(styleDefinition.backgroundColor);
    var color = toCssString(styleDefinition.color);
    var borderColor = toCssString(styleDefinition.borderColor);
    var borderStyle = toCssString(styleDefinition.borderStyle);
    var borderWidth = toCssString(styleDefinition.borderWidth);
    var borderRadius = toCssString(styleDefinition.borderRadius);
    var fontFamily = toCssString(styleDefinition.fontFamily);
    var fontSize = toCssString(styleDefinition.fontSize);
    var fontStyle = toCssString(styleDefinition.fontStyle);
    var fontWeight = toCssString(styleDefinition.fontWeight);
    var textAlign = toCssString(styleDefinition.textAlign);

    if (backgroundColor) {
      style.backgroundColor = backgroundColor;
    }
    if (color) {
      style.color = color;
    }
    if (borderColor) {
      style.borderColor = borderColor;
    }
    if (borderStyle) {
      style.borderStyle = borderStyle as any;
    }
    if (borderWidth) {
      style.borderWidth = borderWidth + (isNaN(Number(borderWidth)) ? '' : 'px');
    }
    if (borderRadius) {
      style.borderRadius = borderRadius + (isNaN(Number(borderRadius)) ? '' : 'px');
    }
    if (fontFamily) {
      style.fontFamily = fontFamily;
    }
    if (fontSize) {
      style.fontSize = fontSize;
    }
    if (fontStyle) {
      style.fontStyle = fontStyle as any;
    }
    if (fontWeight) {
      style.fontWeight = fontWeight as any;
    }
    if (textAlign) {
      style.textAlign = textAlign as any;
    }

    return style;
  }

  private evaluateConditionalStyleRule(row: any, rule: IConditionalStyleRule, fieldsByKey: { [key: string]: IListFieldDefinition }): boolean {
    if (!rule || !rule.conditions || rule.conditions.length === 0) {
      return false;
    }

    var aggregate: boolean | null = null;
    for (var i = 0; i < rule.conditions.length; i += 1) {
      var condition = rule.conditions[i];
      var field = this.resolveFieldByReference(fieldsByKey, condition.field);
      if (!field) {
        continue;
      }

      var resolvedValue = this.resolvePresetFilterValue(condition, field, new Date().getTime());

      var matches = this.rowMatchesFilter(row, field, {
        operator: condition.operator,
        value: resolvedValue.value,
        compareDateOnly: resolvedValue.compareDateOnly
      });

      if (aggregate === null) {
        aggregate = matches;
      } else if (condition.logical === 'or') {
        aggregate = aggregate || matches;
      } else {
        aggregate = aggregate && matches;
      }
    }

    return aggregate === null ? false : aggregate;
  }

  private getConditionalStyleForRow(row: any, fieldsByKey: { [key: string]: IListFieldDefinition }, rules: IConditionalStyleRule[]): IResolvedConditionalStyle {
    var rowStyle: React.CSSProperties = {};
    var columnStylesByFieldKey: { [fieldKey: string]: React.CSSProperties } = {};

    for (var i = 0; i < rules.length; i += 1) {
      var rule = rules[i];
      if (!rule.enabled) {
        continue;
      }

      if (!this.evaluateConditionalStyleRule(row, rule, fieldsByKey)) {
        continue;
      }

      var overrideStyle = this.toReactCssStyle(rule.style);
      if (Object.keys(overrideStyle).length === 0) {
        continue;
      }

      if (rule.scope === 'column') {
        var applyFieldDefinition = this.resolveFieldByReference(fieldsByKey, rule.applyField);
        if (!applyFieldDefinition) {
          continue;
        }

        var applyFieldKey = this.getFieldKey(applyFieldDefinition);
        if (!applyFieldKey) {
          continue;
        }

        var columnStyle = columnStylesByFieldKey[applyFieldKey] || {};
        columnStylesByFieldKey[applyFieldKey] = mergeStyleObjects(columnStyle, overrideStyle);
      } else {
        rowStyle = mergeStyleObjects(rowStyle, overrideStyle);
      }
    }

    return {
      rowStyle: rowStyle,
      columnStylesByFieldKey: columnStylesByFieldKey
    };
  }

  private getMatchedConditionalRuleNames(row: any, fieldsByKey: { [key: string]: IListFieldDefinition }, rules: IConditionalStyleRule[]): string[] {
    var names: string[] = [];
    for (var i = 0; i < rules.length; i += 1) {
      var rule = rules[i];
      if (!rule.enabled) {
        continue;
      }

      if (this.evaluateConditionalStyleRule(row, rule, fieldsByKey)) {
        names.push(rule.key);
      }
    }

    return names;
  }

  private getCommandButtonClass(className?: string, forceIconText?: boolean): string {
    return joinClassNames([
      className || '',
      'gc-command-button',
      this.props.buttonDisplayMode === 'icon' && !forceIconText ? 'gc-command-button-icon-only' : ''
    ]);
  }

  private renderCommandContent(iconName: string, label: string, forceIconText?: boolean): React.ReactNode {
    if (!forceIconText && this.props.buttonDisplayMode !== 'icon' && this.props.buttonDisplayMode !== 'iconText') {
      return label;
    }
    return (
      <span className="gc-command-content">
        <i className={'ms-Icon ms-Icon--' + iconName} aria-hidden="true"></i>
        <span className={this.props.buttonDisplayMode === 'icon' && !forceIconText ? 'gc-visually-hidden' : ''}>{label}</span>
      </span>
    );
  }

  private renderDataRow(
    row: any,
    keySuffix: string,
    displayFields: IListFieldDefinition[],
    fieldsByKey: { [key: string]: IListFieldDefinition },
    conditionalRules: IConditionalStyleRule[]
  ): JSX.Element {
    var rowItemId = this.getRowItemId(row);
    var isSelected = rowItemId > 0 && rowItemId === this.state.selectedItemId;
    var conditionalStyle = this.getConditionalStyleForRow(row, fieldsByKey, conditionalRules);
    return (
      <tr
        key={rowItemId > 0 ? String(rowItemId) : keySuffix}
        onClick={() => this.selectRow(row)}
        tabIndex={this.props.navigationTargetInstanceId ? 0 : undefined}
        onKeyDown={(event) => {
          if (this.props.navigationTargetInstanceId && event.target === event.currentTarget
            && (event.key === 'Enter' || event.key === ' ' || event.key === 'Spacebar')) {
            event.preventDefault();
            this.selectRow(row);
          }
        }}
        className={joinClassNames(['lc-row', isSelected ? 'lc-row-selected' : ''])}
      >
        {!!this.props.navigationTargetInstanceId && this.renderNavigationCell(isSelected)}
        {displayFields.map((field) => {
          var markup = this.getCellMarkup(row, field);
          var isAttachmentField = String(field.TypeAsString || '') === 'Attachments';
          var attachmentCount = isAttachmentField ? this.getAttachmentCountForRow(row, this.getRowFieldValue(row, field)) : 0;
          var urlCell = this.getUrlCellValue(row, field);
          var showItemLink = this.props.showLinkToItem && this.isTitleField(field);
          var itemLinkUrl = showItemLink ? this.getItemLinkUrl(row) : '';
          var linkOpenBehavior = String(this.props.linkOpenBehavior || 'self');
          var itemLinkText = showItemLink ? this.getCellPlainText(row, field) : '';
          var cellFieldKey = this.getFieldKey(field);
          var columnStyle = conditionalStyle.columnStylesByFieldKey[cellFieldKey] || {};
          var mergedCellStyle = mergeStyleObjects(
            mergeStyleObjects(conditionalStyle.rowStyle, columnStyle),
            this.getConfiguredColumnStyle(field)
          );
          return (
            <td key={field.Name} style={mergedCellStyle}>
              {isAttachmentField ? (
                <button type="button" className="gc-attachment-count" disabled={attachmentCount <= 0} title={strings.RuntimeAttachmentsView} aria-label={strings.RuntimeAttachmentsView} onClick={(ev) => {
                  ev.stopPropagation();
                  this.openAttachmentDialog(row);
                }}>
                  <i className="ms-Icon ms-Icon--Attach" aria-hidden="true"></i><span>{attachmentCount}</span>
                </button>
              ) : urlCell ? (
                <a
                  className="lc-item-link"
                  href={urlCell.href}
                  target="_blank"
                  rel="noopener noreferrer"
                  onClick={(ev) => ev.stopPropagation()}
                >
                  {urlCell.text}
                </a>
              ) : showItemLink && itemLinkUrl ? (
                <a
                  className="lc-item-link"
                  href={itemLinkUrl}
                  target={linkOpenBehavior === 'newTab' ? '_blank' : undefined}
                  rel={linkOpenBehavior === 'newTab' ? 'noopener noreferrer' : undefined}
                  onClick={(ev) => {
                    ev.stopPropagation();
                    if (linkOpenBehavior === 'dialog') {
                      ev.preventDefault();
                      this.openItemLinkDialog(itemLinkUrl);
                    } else if (linkOpenBehavior === 'newWindow') {
                      ev.preventDefault();
                      this.openItemLinkWindow(itemLinkUrl);
                    }
                  }}
                >
                  {itemLinkText || strings.RuntimeView}
                </a>
              ) : (
                markup ? <span dangerouslySetInnerHTML={markup} /> : null
              )}
            </td>
          );
        })}
      </tr>
    );
  }

  private renderGroupHeaderRow(group: IListRowGroup, keyPath: string, level: number, totalColumnCount: number, groupingConfig: IListGroupingConfig): JSX.Element {
    var collapsed = this.isGroupCollapsed(keyPath, groupingConfig.collapsedByDefault);
    var count = this.countGroupRows(group);
    var toggleLabel = collapsed ? strings.RuntimeGroupExpand : strings.RuntimeGroupCollapse;
    return (
      <tr key={'group-' + keyPath} className={joinClassNames(['gc-group-row', 'gc-group-row-level-' + String(level)])}>
        <td colSpan={totalColumnCount} style={{ paddingLeft: (10 + level * 20) + 'px' }}>
          <button
            type="button"
            className={this.getCommandButtonClass('gc-group-toggle')}
            title={toggleLabel}
            aria-label={toggleLabel}
            onClick={() => this.toggleGroupCollapsed(keyPath, groupingConfig.collapsedByDefault)}
          >
            {this.renderCommandContent(collapsed ? 'ChevronRight' : 'ChevronDown', toggleLabel)}
          </button>
          <span className="gc-group-label">{group.label}</span>
          {groupingConfig.showCount && <span className="gc-group-count">{formatString(strings.RuntimeGroupItemCount, count)}</span>}
        </td>
      </tr>
    );
  }

  private renderRowGroupRows(
    group: IListRowGroup,
    keyPath: string,
    level: number,
    groupingConfig: IListGroupingConfig,
    totalColumnCount: number,
    displayFields: IListFieldDefinition[],
    fieldsByKey: { [key: string]: IListFieldDefinition },
    conditionalRules: IConditionalStyleRule[]
  ): JSX.Element[] {
    var rowsOutput: JSX.Element[] = [this.renderGroupHeaderRow(group, keyPath, level, totalColumnCount, groupingConfig)];
    if (this.isGroupCollapsed(keyPath, groupingConfig.collapsedByDefault)) {
      return rowsOutput;
    }
    if (group.subGroups.length > 0) {
      for (var i = 0; i < group.subGroups.length; i += 1) {
        var subGroup = group.subGroups[i];
        var subKeyPath = keyPath + '/' + subGroup.key;
        rowsOutput = rowsOutput.concat(this.renderRowGroupRows(
          subGroup, subKeyPath, level + 1, groupingConfig, totalColumnCount, displayFields, fieldsByKey, conditionalRules
        ));
      }
    } else {
      for (var r = 0; r < group.rows.length; r += 1) {
        rowsOutput.push(this.renderDataRow(group.rows[r], keyPath + '-' + String(r), displayFields, fieldsByKey, conditionalRules));
      }
    }
    return rowsOutput;
  }

  public render(): JSX.Element {
    if (!this.props.listName) {
      return <div>{strings.RuntimeNoListSelected}</div>;
    }

    var canOperateOnSelection = this.state.selectedItemId > 0 && (!this.isLibraryBrowsing()
      || this.getProcessedRows().some((row) => this.getRowItemId(row) === this.state.selectedItemId));
    var processedRows = this.getProcessedRows();
    var libraryFileCount = 0;
    if (this.isLibraryBrowsing() && this.state.libraryRoot) {
      libraryFileCount = this.state.libraryViewFlat ? processedRows.length
        : folderDocumentCount(this.state.libraryFolder || this.state.libraryRoot, processedRows);
      if (!this.state.libraryViewFlat) {
        processedRows = folderDocuments(this.state.libraryFolder || this.state.libraryRoot, processedRows);
      }
    }
    var pageSize = this.props.pageSize > 0 ? this.props.pageSize : 0;
    var pageCount = pageSize > 0 ? Math.max(1, Math.ceil(processedRows.length / pageSize)) : 1;
    var currentPage = Math.min(this.state.currentPage, pageCount - 1);
    var visibleRows = pageSize > 0
      ? processedRows.slice(currentPage * pageSize, (currentPage + 1) * pageSize)
      : processedRows;
    var conditionalRules = this.parseConditionalStyleRules();
    var hasActiveFilters = Object.keys(this.state.columnFilters || {}).length > 0;
    var displayFields = this.getDisplayFields();
    var groupingConfig = this.getGroupingConfig();
    var rowGroups = groupingConfig.enabled ? this.buildRowGroups(visibleRows, groupingConfig) : [];
    var totalColumnCount = displayFields.length + (this.props.navigationTargetInstanceId ? 1 : 0);
    var fieldsByKey: { [key: string]: IListFieldDefinition } = {};
    for (var i = 0; i < displayFields.length; i += 1) {
      var fieldsByKeyField = displayFields[i];
      var fieldsByKeyValue = this.getFieldKey(fieldsByKeyField);
      if (fieldsByKeyValue) {
        fieldsByKey[fieldsByKeyValue] = fieldsByKeyField;
      }
    }
    var selectedRow: any = null;
    var selectedMatchedRuleNames: string[] = [];
    if (this.props.isEditMode && this.state.selectedItemId > 0) {
      for (var selectedIndex = 0; selectedIndex < processedRows.length; selectedIndex += 1) {
        var selectedCandidate = processedRows[selectedIndex];
        if (this.getRowItemId(selectedCandidate) === this.state.selectedItemId) {
          selectedRow = selectedCandidate;
          break;
        }
      }

      if (selectedRow) {
        selectedMatchedRuleNames = this.getMatchedConditionalRuleNames(selectedRow, fieldsByKey, conditionalRules);
      }
    }
    var containerStyle: any = {
      '--lc-body-text-color': this.props.bodyTextColor || 'inherit',
      '--lc-body-font-family': this.props.bodyFontFamily || 'inherit',
      '--lc-body-font-size': this.props.bodyFontSize || '14px',
      '--lc-body-font-style': this.props.bodyFontStyle || 'normal',
      '--lc-body-font-weight': this.props.bodyFontBold ? 'bold' : 'normal',
      '--lc-body-text-align': this.props.bodyTextAlign || 'left',
      '--lc-selected-text-color': this.props.selectedTextColor || this.props.bodyTextColor || 'inherit',
      '--lc-selected-bg-color': this.props.selectedBackgroundColor || '#eef6ff',
      '--lc-selected-font-style': this.props.selectedFontStyle || this.props.bodyFontStyle || 'normal',
      '--lc-selected-font-weight': this.props.selectedFontBold ? 'bold' : (this.props.bodyFontBold ? 'bold' : 'normal'),
      '--lc-header-text-color': this.props.headerTextColor || 'inherit',
      '--lc-header-bg-color': this.props.headerBackgroundColor || '#ffffff',
      '--lc-header-font-family': this.props.headerFontFamily || 'inherit',
      '--lc-header-font-size': this.props.headerFontSize || '14px',
      '--lc-header-font-style': this.props.headerFontStyle || 'normal',
      '--lc-header-font-weight': this.props.headerFontBold ? 'bold' : 'normal',
      '--lc-header-text-align': this.props.headerTextAlign || 'left',
      '--lc-table-bg-color': this.props.tableBackgroundColor || '#ffffff',
      '--lc-table-border-color': this.props.tableBorderColor || '#ccc',
      '--lc-table-border-width': this.props.tableBorderWidth || '1px',
      '--lc-table-corner-radius': this.props.tableCornerStyle === 'rounded'
        ? (typeof this.props.tableCornerRadius === 'number' ? this.props.tableCornerRadius : 8) + 'px'
        : '0px',
      '--lc-row-line-width': (typeof this.props.tableRowLineWidth === 'number' ? this.props.tableRowLineWidth : 1) + 'px',
      '--lc-alternate-row-color': this.props.alternateRowShading
        ? (this.props.alternateRowShadingColor || '#f9f9f9')
        : 'transparent',
      '--lc-button-text-color': this.props.buttonTextColor || '#000000',
      '--lc-button-bg-color': this.props.buttonBackgroundColor || '#f0f0f0',
      '--lc-button-font-family': this.props.buttonFontFamily || 'inherit',
      '--lc-button-font-size': this.props.buttonFontSize || '14px',
      '--lc-button-font-style': this.props.buttonFontStyle || 'normal',
      '--lc-button-font-weight': this.props.buttonFontBold ? 'bold' : 'normal',
      '--lc-button-corner-radius': this.props.buttonCornerStyle === 'rounded'
        ? (typeof this.props.buttonCornerRadius === 'number' ? this.props.buttonCornerRadius : 4) + 'px'
        : '0px',
      '--lc-webpart-bg-color': this.props.webpartBackgroundColor || '#ffffff',
      '--lc-webpart-border-color': this.props.webpartBorderColor || '#ccc',
      '--lc-webpart-border-width': (this.props.webpartBorderWidth || 0) + 'px',
      '--lc-webpart-corner-style': this.props.cornerStyle === 'rounded'
        ? (typeof this.props.cornerRadius === 'number' ? this.props.cornerRadius : 12) + 'px'
        : '0px'
    };

    return (
      <div className="lc-root" style={containerStyle}>
        {(this.state.displayFormUrl || this.state.displayFormLoading || this.state.displayFormError)
          && <div className="lc-form-dialog-backdrop" role="presentation">
            <section className="lc-form-dialog" role="dialog" aria-modal="true" aria-label="Item details"
              onClick={(event) => event.stopPropagation()}>
              <button type="button" className="lc-form-dialog-close" aria-label="Close item details"
                title="Close item details" onClick={() => this.closeDefaultDisplayForm()}>&times;</button>
              {this.state.displayFormLoading && <div className="lc-form-dialog-message">Loading item...</div>}
              {this.state.displayFormError && <div className="lc-form-dialog-error">{this.state.displayFormError}</div>}
              {this.state.displayFormUrl && <iframe ref={this.setDisplayFormFrameRef} className="lc-form-dialog-frame"
                src={this.state.displayFormUrl} title="Item details" />}
            </section>
          </div>}
        {this.renderLibraryNavigation()}
        {!!this.state.libraryNotice && <div role="status" className="lc-status">{this.state.libraryNotice}</div>}
        {!!this.state.libraryError && <div role="alert" className="lc-navigation-error">{this.state.libraryError}</div>}
        <div className="lc-toolbar">
          {this.props.showViewSelector && !this.state.embeddedByReportForms && (
            <label>
              <span style={{ marginRight: '6px' }}>{strings.RuntimeViewLabel}</span>
              {this.props.showViewAsDropdown !== false ? (
                <select
                  value={this.state.selectedViewId}
                  onChange={(ev) => this.setState({ selectedViewId: ev.currentTarget.value })}
                >
                  {this.props.views.map((view) => {
                    return <option key={view.key} value={view.key}>{view.text}</option>;
                  })}
                </select>
              ) : (
                <span className="gc-view-static-label">{this.getSelectedViewLabel()}</span>
              )}
            </label>
          )}
          {this.props.showRefresh && !this.state.embeddedByReportForms && <button type="button" className={this.getCommandButtonClass()} title={strings.RuntimeRefresh} aria-label={strings.RuntimeRefresh} onClick={() => this.loadRows()}>{this.renderCommandContent('Refresh', strings.RuntimeRefresh)}</button>}
          {this.props.showAdd && !this.state.embeddedByReportForms && (
            <button
              type="button"
              className={this.getCommandButtonClass()}
              title={strings.RuntimeNew}
              aria-label={strings.RuntimeNew}
              onClick={() => {
                this.setState({ selectedItemId: 0, selectedMode: 'new', navigationError: '' });
                this.props.onSelectionChange(0, 'new');
                if (this.props.navigationTargetInstanceId) { this.navigateToTarget(); }
              }}
            >
              {this.renderCommandContent('Add', strings.RuntimeNew)}
            </button>
          )}
          {this.state.selectedMode === 'new' && !!this.state.navigationError &&
            <div className="lc-navigation-error" role="alert">{this.state.navigationError}</div>}
          {this.props.showEdit && !this.state.embeddedByReportForms && (
            <button
              type="button"
              className={this.getCommandButtonClass()}
              disabled={!canOperateOnSelection}
              title={strings.RuntimeEdit}
              aria-label={strings.RuntimeEdit}
              onClick={() => {
                this.setState({ selectedMode: 'edit', navigationError: '' });
                this.props.onSelectionChange(this.state.selectedItemId, 'edit');
                if (this.props.navigationTargetInstanceId) { this.navigateToTarget(); }
              }}
            >
              {this.renderCommandContent('Edit', strings.RuntimeEdit)}
            </button>
          )}
          {this.props.showView && !this.state.embeddedByReportForms && (
            <button
              type="button"
              className={this.getCommandButtonClass()}
              disabled={!canOperateOnSelection}
              title={strings.RuntimeView}
              aria-label={strings.RuntimeView}
              onClick={() => {
                this.setState({ selectedMode: 'view', navigationError: '' });
                this.props.onSelectionChange(this.state.selectedItemId, 'view');
                if (this.props.navigationTargetInstanceId) { this.navigateToTarget(); }
              }}
            >
              {this.renderCommandContent('View', strings.RuntimeView)}
            </button>
          )}
          {this.props.showDelete && !this.state.embeddedByReportForms && (
            <button
              type="button"
              className={this.getCommandButtonClass()}
              disabled={!canOperateOnSelection || this.state.deleting}
              title={strings.RuntimeDelete}
              aria-label={strings.RuntimeDelete}
              onClick={() => this.deleteSelected()}
            >
              {this.renderCommandContent('Delete', strings.RuntimeDelete)}
            </button>
          )}
        </div>

        {this.props.isEditMode && (
          <div className="lc-status">
            <div>{formatString(strings.RuntimeSelectedItem, this.state.selectedItemId || 0)}</div>
            <div>{formatString(strings.RuntimeSelectedMode, this.state.selectedMode)}</div>
            <div>{formatString(strings.RuntimeConditionalStyleMatches, selectedMatchedRuleNames.length > 0 ? selectedMatchedRuleNames.join(', ') : strings.RuntimeConditionalStyleMatchesNone)}</div>
            {!canOperateOnSelection && <div>{strings.RuntimeSelectRowPrompt}</div>}
          </div>
        )}

        {this.state.loading && <div>{strings.RuntimeLoading}</div>}
        {!!this.state.error && <div>{this.state.error}</div>}
        {!this.state.loading && !this.state.error && (!this.state.libraryError || !!this.state.libraryRoot) && processedRows.length === 0 && (
          <div>{hasActiveFilters ? strings.RuntimeNoItemsAfterFilter : strings.RuntimeNoItems}</div>
        )}

        {!this.state.loading && !this.state.error && (processedRows.length > 0 || hasActiveFilters) && (
          <div className="lc-table-container">
            <div className="lc-sticky-header-viewport" ref={this._setStickyHeaderViewportRef}></div>
            <div className="lc-table-wrap" ref={this._setTableWrapRef}>
            {this.state.showScrollArrows && (
              <button
                type="button"
                className="lc-scroll-arrow lc-scroll-arrow-left"
                style={{ top: this.state.scrollArrowTop + 'px', left: (this.state.scrollArrowLeft + 6) + 'px' }}
                title={strings.RuntimeScrollLeft}
                aria-label={strings.RuntimeScrollLeft}
                onClick={() => this.scrollTableHorizontally(-1)}
              >&#8249;</button>
            )}
            {this.state.showScrollArrows && (
              <button
                type="button"
                className="lc-scroll-arrow lc-scroll-arrow-right"
                style={{ top: this.state.scrollArrowTop + 'px', right: (this.state.scrollArrowRight + 6) + 'px' }}
                title={strings.RuntimeScrollRight}
                aria-label={strings.RuntimeScrollRight}
                onClick={() => this.scrollTableHorizontally(1)}
              >&#8250;</button>
            )}
            <table className="lc-table">
              <thead ref={this._setTableHeadRef}>
                <tr>
                  {!!this.props.navigationTargetInstanceId && <th className="lc-navigation-header" scope="col"><span className="gc-visually-hidden">{strings.RuntimeGoToDetails}</span></th>}
                  {displayFields.map((field) => {
                    var fieldKey = this.getFieldKey(field);
                    var sortActive = this.state.sortFieldName === fieldKey;
                    var filterActive = !!this.state.columnFilters[fieldKey];
                    var sortIndicator = '';
                    if (sortActive && this.state.sortDirection === 'asc') {
                      sortIndicator = ' ▲';
                    } else if (sortActive && this.state.sortDirection === 'desc') {
                      sortIndicator = ' ▼';
                    }

                    return (
                      <th key={field.Name} style={this.getConfiguredColumnStyle(field)}>
                        <div className="lc-header-cell">
                          <button
                            type="button"
                            className="lc-header-title"
                            onClick={(ev) => {
                              ev.stopPropagation();
                              this.toggleSort(field);
                            }}
                            title={strings.RuntimeSortToggle}
                          >
                            {field.DisplayName || field.Name || strings.ColumnIdFallback}{sortIndicator}
                          </button>
                          <div className="lc-header-actions">
                            <button
                              type="button"
                              className={this.getCommandButtonClass(joinClassNames(['lc-header-action', filterActive ? 'lc-header-action-active' : '']))}
                              title={strings.RuntimeFilterTitle}
                              aria-label={strings.RuntimeFilterTitle}
                              onClick={(ev) => {
                                ev.preventDefault();
                                ev.stopPropagation();
                                if (this.state.activeFilterFieldName === fieldKey) {
                                  this.closeFilter();
                                } else {
                                  this.openFilter(field, ev.currentTarget);
                                }
                              }}
                            >
                              {this.renderCommandContent('Filter', strings.RuntimeFilterIcon)}
                            </button>
                          </div>
                          {this.state.activeFilterFieldName === fieldKey && (
                            <div
                              className="lc-filter-popover"
                              style={this.state.filterPopoverStyle}
                              onClick={(ev) => {
                                ev.stopPropagation();
                              }}
                            >
                              {this.state.activeFilterIsDate ? (
                                <div>
                                  {field.DisplayFormat !== 0 && (
                                    <label className="lc-filter-label">
                                      <input type="checkbox" aria-label={strings.RuntimeFilterIncludeTimeLabel} checked={!this.state.activeFilterCompareDateOnly} onChange={(ev) => this.changeDateFilterMode(ev.currentTarget.checked)} />
                                      {strings.RuntimeFilterIncludeTimeLabel}
                                    </label>
                                  )}
                                  {this.state.activeFilterCompareDateOnly && <div>{strings.RuntimeFilterSingleDateHelp}</div>}
                                  <label className="lc-filter-label">{this.state.activeFilterCompareDateOnly ? strings.RuntimeFilterDateLabel : strings.RuntimeFilterDateTimeLabel}</label>
                                  <div className="lc-date-input-row">
                                    {this.state.activeFilterCompareDateOnly ? (
                                      <input className="lc-filter-input" type="text" placeholder="YYYY-MM-DD" value={this.state.draftFilterValue} onChange={(ev) => this.setState({ draftFilterValue: ev.currentTarget.value })} />
                                    ) : this.props.timeDisplayFormat !== '12hour' ? (
                                      <DateTime24HourInput value={this.state.draftFilterValue} minuteIncrement={this.props.timeMinuteIncrement} ariaLabel={strings.RuntimeFilterDateTimeLabel} onChange={(nextValue) => this.setState({ draftFilterValue: nextValue })} />
                                    ) : (
                                      <input className="lc-filter-input" type="datetime-local" value={this.state.draftFilterValue} lang="en-US" step={String(this.props.timeMinuteIncrement * 60)} onChange={(ev) => this.setState({ draftFilterValue: ev.currentTarget.value })} />
                                    )}
                                    {this.state.activeFilterCompareDateOnly && <button type="button" className="lc-date-picker-button gc-compact-icon-button" title="Choose from date" aria-label="Choose from date" onClick={() => this.toggleDatePicker('start')}><i className="ms-Icon ms-Icon--Calendar" aria-hidden="true"></i></button>}
                                  </div>
                                  <label className="lc-filter-label">{this.state.activeFilterCompareDateOnly ? strings.RuntimeFilterEndDateLabel : strings.RuntimeFilterEndDateTimeLabel}</label>
                                  <div className="lc-date-input-row">
                                    {this.state.activeFilterCompareDateOnly ? (
                                      <input className="lc-filter-input" type="text" placeholder="YYYY-MM-DD" value={this.state.draftFilterEndValue} onChange={(ev) => this.setState({ draftFilterEndValue: ev.currentTarget.value })} />
                                    ) : this.props.timeDisplayFormat !== '12hour' ? (
                                      <DateTime24HourInput value={this.state.draftFilterEndValue} minuteIncrement={this.props.timeMinuteIncrement} ariaLabel={strings.RuntimeFilterEndDateTimeLabel} onChange={(nextValue) => this.setState({ draftFilterEndValue: nextValue })} />
                                    ) : (
                                      <input className="lc-filter-input" type="datetime-local" value={this.state.draftFilterEndValue} lang="en-US" step={String(this.props.timeMinuteIncrement * 60)} onChange={(ev) => this.setState({ draftFilterEndValue: ev.currentTarget.value })} />
                                    )}
                                    {this.state.activeFilterCompareDateOnly && <button type="button" className="lc-date-picker-button gc-compact-icon-button" title="Choose to date" aria-label="Choose to date" onClick={() => this.toggleDatePicker('end')}><i className="ms-Icon ms-Icon--Calendar" aria-hidden="true"></i></button>}
                                  </div>
                                  {this.state.activeFilterCompareDateOnly && this.renderDatePicker()}
                                </div>
                              ) : (
                                <div>
                                  <label className="lc-filter-label">{strings.RuntimeFilterOperatorLabel}</label>
                                  <select className="lc-filter-select" value={this.state.draftFilterOperator} onChange={(ev) => this.setState({ draftFilterOperator: ev.currentTarget.value as FilterOperator })}>
                                    {this.getFilterOperatorOptions(field).map((option) => {
                                      return <option key={option.key} value={option.key}>{option.label}</option>;
                                    })}
                                  </select>
                                  <label className="lc-filter-label">{strings.RuntimeFilterValueLabel}</label>
                                  {this.state.activeFilterOptionsLoading && <div role="status">{strings.RuntimeLoading}</div>}
                                  {!!this.state.activeFilterOptionsError && <div role="alert">{this.state.activeFilterOptionsError}</div>}
                                  {!this.state.activeFilterOptionsLoading && !this.state.activeFilterOptionsError
                                    && this.state.activeFilterIsMultiSelect && (
                                    <div className="lc-filter-options" role="group" aria-label={strings.RuntimeFilterValueLabel}>
                                      {this.getActiveFilterOptions().length === 0 && <div>{strings.RuntimeFilterNoOptions}</div>}
                                      {this.getActiveFilterOptions().map((option: IFilterOption) => (
                                        <label key={option.value} className="lc-filter-option">
                                          <input type="checkbox" checked={this.state.draftFilterValues.indexOf(option.value) >= 0}
                                            onChange={(ev) => this.toggleFilterValue(option.value, ev.currentTarget.checked)} />
                                          <span>{option.text}</span>
                                        </label>
                                      ))}
                                    </div>
                                  )}
                                  {!this.state.activeFilterOptionsLoading && !this.state.activeFilterOptionsError
                                    && !this.state.activeFilterIsMultiSelect
                                    && (this.state.activeFilterOptions.length > 0 || this.isLookupFilterField(field)
                                      || this.state.activeFilterFieldType === 'choice' || this.state.activeFilterFieldType === 'multichoice'
                                      || this.state.activeFilterFieldType === 'boolean')
                                    && <select className="lc-filter-select" value={this.state.draftFilterValue} onChange={(ev) => this.setState({ draftFilterValue: ev.currentTarget.value })}>
                                      <option value="">{strings.RuntimeFilterSelectValue}</option>
                                      {this.state.activeFilterOptions.map((option: IFilterOption) => <option key={option.value} value={option.value}>{option.text}</option>)}
                                    </select>}
                                  {!this.state.activeFilterOptionsLoading && !this.state.activeFilterOptionsError
                                    && this.state.activeFilterOptions.length === 0 && !this.isLookupFilterField(field)
                                    && this.state.activeFilterFieldType !== 'choice' && this.state.activeFilterFieldType !== 'multichoice'
                                    && this.state.activeFilterFieldType !== 'boolean'
                                    && <input className="lc-filter-input" type={this.state.activeFilterFieldType === 'number' || this.state.activeFilterFieldType === 'currency' || this.state.activeFilterFieldType === 'integer' || this.state.activeFilterFieldType === 'counter' ? 'number' : 'text'} value={this.state.draftFilterValue} placeholder={strings.RuntimeFilterValuePlaceholder} onChange={(ev) => this.setState({ draftFilterValue: ev.currentTarget.value })} onKeyDown={(ev) => {
                                    if (ev.key === 'Enter') {
                                      this.applyActiveFilter();
                                    }
                                  }} />}
                                </div>
                              )}
                              <div className="lc-filter-actions">
                                <button type="button" className={this.getCommandButtonClass()} title={strings.RuntimeFilterApply} aria-label={strings.RuntimeFilterApply} disabled={this.state.activeFilterIsMultiSelect && (this.state.activeFilterOptionsLoading || !!this.state.activeFilterOptionsError)} onClick={() => this.applyActiveFilter()}>{this.renderCommandContent('CheckMark', strings.RuntimeFilterApply)}</button>
                                <button type="button" className={this.getCommandButtonClass()} title={strings.RuntimeFilterClear} aria-label={strings.RuntimeFilterClear} onClick={() => this.clearActiveFilter()}>{this.renderCommandContent('ClearFilter', strings.RuntimeFilterClear)}</button>
                                <button type="button" className={this.getCommandButtonClass()} title={strings.RuntimeFilterClose} aria-label={strings.RuntimeFilterClose} onClick={() => this.closeFilter()}>{this.renderCommandContent('Cancel', strings.RuntimeFilterClose)}</button>
                              </div>
                            </div>
                          )}
                        </div>
                      </th>
                    );
                  })}
                </tr>
              </thead>
              <tbody>
                {groupingConfig.enabled
                  ? rowGroups.reduce((accumulated: JSX.Element[], group) => accumulated.concat(this.renderRowGroupRows(
                      group, group.key, 0, groupingConfig, totalColumnCount, displayFields, fieldsByKey, conditionalRules
                    )), [] as JSX.Element[])
                  : visibleRows.map((row, index) => this.renderDataRow(row, String(index), displayFields, fieldsByKey, conditionalRules))}
              </tbody>
            </table>
            </div>
          </div>
        )}
        {!this.state.loading && !this.state.error && (!this.isLibraryBrowsing() || !!this.state.libraryRoot) && (
          <div className="lc-footer">
            <div className="lc-total-items">{this.isLibraryBrowsing()
              ? this.getLibraryCountLabel(libraryFileCount, true) : this.state.nextPageHref
              ? strings.RuntimeLoadedItemsLabel.replace('{0}', String(processedRows.length))
              : formatString(strings.RuntimeTotalItemsLabel, processedRows.length)}</div>
            {pageSize > 0 && (pageCount > 1 || !!this.state.nextPageHref) && (
              <div className="lc-pagination">
                <button
                  type="button"
                  className={this.getCommandButtonClass()}
                  disabled={currentPage === 0}
                  title={strings.RuntimePreviousPage}
                  aria-label={strings.RuntimePreviousPage}
                  onClick={() => this.setState({ currentPage: Math.max(0, currentPage - 1) })}
                >
                  {this.renderCommandContent('ChevronLeft', strings.RuntimePreviousPage)}
                </button>
                <span>{(this.state.nextPageHref ? strings.RuntimePageStatusMore : strings.RuntimePageStatus).replace('{0}', String(currentPage + 1)).replace('{1}', String(pageCount)).replace('{2}', String(pageSize))}</span>
                <button
                  type="button"
                  className={this.getCommandButtonClass()}
                  disabled={this.state.loadingMore || (currentPage >= pageCount - 1 && !this.state.nextPageHref)}
                  title={strings.RuntimeNextPage}
                  aria-label={strings.RuntimeNextPage}
                  onClick={() => this.goToNextPage(currentPage, pageCount)}
                >
                  {this.renderCommandContent('ChevronRight', strings.RuntimeNextPage)}
                </button>
                {this.state.loadingMore && <span>{strings.RuntimeLoadingMore}</span>}
              </div>
            )}
          </div>
        )}
        {this.renderAttachmentDialog()}
      </div>
    );
  }
}