import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version, DisplayMode } from '@microsoft/sp-core-library';
import { SPHttpClient } from '@microsoft/sp-http';
import {
  BaseClientSideWebPart,
  IPropertyPaneConfiguration,
  PropertyPaneButton,
  PropertyPaneButtonType,
  PropertyPaneCheckbox,
  PropertyPaneDropdown,
  PropertyPaneLabel,
  PropertyPaneTextField,
  PropertyPaneSlider
} from '@microsoft/sp-webpart-base';
import { PropertyPaneCustomField } from '@microsoft/sp-webpart-base/lib/propertyPane/propertyPaneFields/propertyPaneCustomField/PropertyPaneCustomField';
import { PropertyFieldColorPicker, PropertyFieldColorPickerStyle } from '@pnp/spfx-property-controls/lib/PropertyFieldColorPicker';

import * as strings from 'GridControlWebPartStrings';
import { GridControl, IGridControlColumnConfiguration, IGridControlViewOption } from './components/GridControl';
import { GridDesigner } from './components/GridDesigner';
import { getPageNavigationTargets, navigateToPageTarget } from './components/PageNavigation';
import { releaseOptionalFullWidth, updateResponsiveOptionalFullWidth } from '../shared/deterministicFullWidth';
import { applyOverrideCss, PropertyPaneOverrideCss } from '../shared/overrideCss';
import { ensureInstanceName } from '../shared/instanceNames';

var packageSolutionConfig: any = require('../../../config/package-solution.json');

export interface IDynamicDataPropertyDefinitionCompat {
  id: string;
  title: string;
  description?: string;
}

export interface IDynamicDataSourceMetadataCompat {
  title: string;
  description?: string;
  alias?: string;
  componentId?: string;
  instanceId?: string;
}

export interface IGridControlWebPartProps {
  appearanceMode?: 'manual' | 'siteTheme' | 'siteThemeOverrides';
  forceFullWidth?: boolean;
  description: string;
  instanceName?: string;
  instanceNameGeneratedFor?: string;
  navigationTargetInstanceId?: string;
  listName: string;
  viewId: string;
  viewColumns?: IGridControlColumnConfiguration[];
  gridSchemaJson?: string;
  pageSize?: number | string;
  fetchBatchSize?: number | string;
  showViewSelector: boolean;
  showViewAsDropdown?: boolean;
  showRefresh: boolean;
  matchingDocumentFolders?: boolean;
  libraryLoadingMode?: string;
  showAdd: boolean;
  showEdit?: boolean;
  showAddAttachments?: boolean;
  showDelete: boolean;
  showHistory?: boolean;
  actionButtonsPosition?: string;
  buttonDisplayMode?: string;
  readSecurityGroupId?: string;
  editSecurityGroupId?: string;
  readAccessDeniedMessage?: string;
  editAccessDeniedMessage?: string;
  showLinkToItem: boolean;
  linkTargetPageUrl: string;
  linkTargetIdParam: string;
  includeReturnUrlParam: boolean;
  excludeFromTabs?: boolean;
  overrideCssUrl?: string;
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
  timeMinuteIncrement?: number | string;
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
  webpartBackgroundColor: string;
  webpartBorderColor: string;
  webpartBorderWidth: number;
  filterJson?: string;
  filterDesignerField?: string;
  filterDesignerOperator?: 'eq' | 'ne' | 'gt' | 'ge' | 'lt' | 'le' | 'contains' | 'startswith' | 'endswith' | 'notcontains';
  filterDesignerLogical?: 'and' | 'or';
  filterDesignerValueType?: 'static' | 'expression' | 'fieldValue';
  filterDesignerValue?: string;
  filterDesignerSelectedIndex?: string;
  filterDesignerLookupPick?: string;
  conditionalStyleJson?: string;
  conditionalStyleRuleName?: string;
  conditionalStyleScope?: 'row' | 'column';
  conditionalStyleApplyField?: string;
  conditionalStyleConditionField?: string;
  conditionalStyleConditionOperator?: 'eq' | 'ne' | 'gt' | 'ge' | 'lt' | 'le' | 'contains' | 'startswith' | 'endswith' | 'notcontains';
  conditionalStyleConditionLogical?: 'and' | 'or';
  conditionalStyleConditionValueType?: 'static' | 'expression';
  conditionalStyleConditionValue?: string;
  conditionalStyleEnabled?: boolean;
  conditionalStylePriority?: string;
  conditionalStyleBackgroundColor?: string;
  conditionalStyleForegroundColor?: string;
  conditionalStyleBorderColor?: string;
  conditionalStyleBorderStyle?: string;
  conditionalStyleBorderWidth?: number;
  conditionalStyleCornerStyle?: string;
  conditionalStyleBorderRadius?: number;
  conditionalStyleFontFamily?: string;
  conditionalStyleFontSize?: string;
  conditionalStyleFontStyle?: string;
  conditionalStyleFontWeight?: string;
  conditionalStyleTextAlign?: string;
  conditionalStyleSelectedIndex?: string;
  conditionalStyleLookupPick?: string;
}

export interface IDropdownOption {
  key: string | number;
  text: string;
}

function escapeODataText(value: string): string {
  return value.replace(/'/g, "''");
}

function normalizeQueryParamName(value: string | undefined, fallback: string): string {
  var normalized = String(value || '').trim();
  if (!normalized || normalized.toLowerCase() === 'id') {
    return fallback;
  }

  return normalized;
}

function normalizePageSize(value: number | string | undefined): number {
  var parsed = parseInt(String(value === undefined || value === null ? '' : value), 10);
  return !isNaN(parsed) && parsed > 0 ? Math.min(100, parsed) : 50;
}

function normalizeFetchBatchSize(value: number | string | undefined): number {
  var parsed = parseInt(String(value === undefined || value === null ? '' : value), 10);
  return !isNaN(parsed) ? Math.max(100, Math.min(2000, parsed)) : 500;
}

function normalizeStringCollection(value: any): string[] {
  var source = value && value.results ? value.results : value;
  if (!Array.isArray(source)) {
    return [];
  }

  return source.map(function(item: any) {
    return String(item && item.Name !== undefined ? item.Name : item || '');
  }).filter(function(item: string) {
    return !!item;
  });
}

export default class GridControlWebPart extends BaseClientSideWebPart<IGridControlWebPartProps> {
  private _currentTheme: any;
  private _lists: IDropdownOption[] = [];
  private _versioningEnabledByListName: { [listName: string]: boolean } = {};
  private _sitePages: IDropdownOption[] = [];
  private _views: IGridControlViewOption[] = [];
  private _listFields: IDropdownOption[] = [];
  private _siteGroups: IDropdownOption[] = [];
  private _selectedItemId: number = 0;
  private _selectedMode: string = 'view';
  private _searchResultCount: number = 0;
  private _dynamicDataSourceManager: any;
  private _filterJsonValidationMessage: string = '';
  private _filterDesignerMessage: string = '';
  private _showFilterExpressionHelp: boolean = false;
  private _conditionalStyleJsonValidationMessage: string = '';
  private _conditionalStyleDesignerMessage: string = '';
  private _showConditionalStyleExpressionHelp: boolean = false;
  private _isEditingConditionalStyle: boolean = false;
  private _conditionalStyleDesignerRevision: number = 0;
  private _fieldTypeByInternalName: { [internalName: string]: string } = {};
  private _fieldDisplayFormatByInternalName: { [internalName: string]: number } = {};
  private _fieldChoicesByInternalName: { [internalName: string]: string[] } = {};
  private _fieldLookupListByInternalName: { [internalName: string]: string } = {};
  private _fieldLookupValueByInternalName: { [internalName: string]: string } = {};
  private _filterLookupItemOptions: IDropdownOption[] = [];
  private _conditionalStyleLookupItemOptions: IDropdownOption[] = [];
  private _filterLookupMessage: string = '';
  private _conditionalStyleLookupMessage: string = '';
  private _filterLookupLoadSequence: number = 0;
  private _conditionalStyleLookupLoadSequence: number = 0;
  private _isGridDesignerOpen: boolean = false;
  private _externalSearchFilterJson: string = '';
  private _externalSearchExecutionMode: string = 'local';
  private _searchSourceHandlers: { [sourceId: string]: () => void } = {};
  private _searchSourceDiscoveryTimer: number = 0;
  private _searchSourceDiscoveryAttempts: number = 0;

  public constructor() {
    super();
    this.onPropertyPaneFieldChanged = this.onPropertyPaneFieldChanged.bind(this);
  }

  public get id(): string {
    return this.context.instanceId;
  }

  public get metadata(): IDynamicDataSourceMetadataCompat {
    var instanceName = String(this.properties.instanceName || '').trim();
    return {
      title: instanceName || strings.DynamicSourceTitle,
      description: strings.DynamicSourceDescription,
      alias: this.context.manifest.alias,
      componentId: this.context.manifest.id,
      instanceId: this.context.instanceId,
    };
  }

  public getPropertyDefinitions(): ReadonlyArray<IDynamicDataPropertyDefinitionCompat> {
    return [
      {
        id: 'instanceName',
        title: strings.PropInstanceNameLabel,
        description: strings.PropInstanceNameDescription,
      },
      {
        id: 'listName',
        title: 'Configured list name',
        description: 'The SharePoint list configured for this Grid Control.',
      },
      {
        id: 'selectedItemId',
        title: strings.DynamicPropertySelectedItemIdTitle,
        description: strings.DynamicPropertySelectedItemIdDescription,
      },
      {
        id: 'selectedMode',
        title: strings.DynamicPropertySelectedModeTitle,
        description: strings.DynamicPropertySelectedModeDescription,
      },
      {
        id: 'searchMetadata',
        title: 'Search metadata',
        description: 'List and field metadata for connected Search Control web parts.',
      },
      {
        id: 'searchResultCount',
        title: 'Search result count',
        description: 'Number of filtered items. Folder-scoped library loading counts only files in the current folder, excluding subfolders.',
      }
    ];
  }

  public getPropertyValue(propertyId: string): any {
    if (propertyId === 'instanceName') {
      return String(this.properties.instanceName || '').trim();
    }

    if (propertyId === 'listName') {
      return String(this.properties.listName || '').trim();
    }

    if (propertyId === 'selectedItemId') {
      return this._selectedItemId;
    }

    if (propertyId === 'selectedMode') {
      return this._selectedMode;
    }
    if (propertyId === 'searchMetadata') {
      return this.getSearchMetadata();
    }
    if (propertyId === 'searchResultCount') {
      return this._searchResultCount;
    }

    throw new Error('Bad property id');
  }

  public render(): void {
    this.domElement.setAttribute('data-spse-instance-id', this.context.instanceId);
    this.domElement.setAttribute('data-spse-control-title', this.title || '');
    this.domElement.setAttribute('data-spse-exclude-from-tabs', String(this.properties.excludeFromTabs === true));
    applyOverrideCss(this.properties.overrideCssUrl || '', this.context.instanceId);
    updateResponsiveOptionalFullWidth(this.domElement, this.context.instanceId, this.properties.forceFullWidth === true);
    if (this._isGridDesignerOpen) {
      const designerElement: React.ReactElement<any> = React.createElement(GridDesigner, {
        context: this.context,
        listName: this.properties.listName || '',
        viewId: this.properties.viewId || '',
        schemaJson: this.properties.gridSchemaJson || '',
        enableDiagnostics: this.properties.enableDiagnostics !== false,
        onSave: (schemaJson: string) => this.saveGridDesign(schemaJson),
        onCancel: () => this.closeGridDesigner()
      });
      ReactDom.render(designerElement, this.domElement);
      return;
    }

    const element: React.ReactElement<any> = React.createElement(GridControl, {
      context: this.context,
      listName: this.properties.listName || '',
      defaultViewId: this.properties.viewId || '',
      views: this._views,
      viewColumns: this.properties.viewColumns || [],
      gridSchemaJson: this.properties.gridSchemaJson || '',
      pageSize: normalizePageSize(this.properties.pageSize),
      fetchBatchSize: normalizeFetchBatchSize(this.properties.fetchBatchSize),
      isEditMode: this.displayMode === DisplayMode.Edit,
      showViewSelector: this.properties.showViewSelector === true,
      showViewAsDropdown: this.properties.showViewAsDropdown !== false,
      showRefresh: this.properties.showRefresh !== false,
      matchingDocumentFolders: this.properties.matchingDocumentFolders === true,
      libraryLoadingMode: this.properties.libraryLoadingMode || (this.properties.matchingDocumentFolders === true ? 'recursive' : 'folder'),
      showAdd: this.properties.showAdd !== false,
      showEdit: this.properties.showEdit !== false,
      showAddAttachments: this.properties.showAddAttachments !== false,
      showDelete: this.properties.showDelete !== false,
      showHistory: this.properties.showHistory !== false,
      historyAvailable: this.isSelectedListVersioningEnabled(),
      actionButtonsPosition: this.properties.actionButtonsPosition === 'end' ? 'end' : 'beginning',
      buttonDisplayMode: this.properties.buttonDisplayMode === 'text' || this.properties.buttonDisplayMode === 'iconText'
        ? this.properties.buttonDisplayMode : 'icon',
      readSecurityGroupId: this.properties.readSecurityGroupId || '',
      editSecurityGroupId: this.properties.editSecurityGroupId || '',
      readAccessDeniedMessage: this.properties.readAccessDeniedMessage || strings.RuntimeReadAccessDenied,
      editAccessDeniedMessage: this.properties.editAccessDeniedMessage || strings.RuntimeEditAccessDenied,
      showLinkToItem: this.properties.showLinkToItem === true,
      linkTargetPageUrl: this.properties.linkTargetPageUrl === '__defaultForm__'
        ? '' : (this.properties.linkTargetPageUrl || ''),
      linkTargetIdParam: this.properties.linkTargetIdParam || 'itemid',
      includeReturnUrlParam: this.properties.includeReturnUrlParam === true,
      enableDiagnostics: this.properties.enableDiagnostics !== false,
      bodyTextColor: this.resolveAppearanceValue(this.properties.bodyTextColor, this.getThemeColor('bodyText', 'neutralPrimary'), ''),
      bodyFontFamily: this.resolveAppearanceValue(this.properties.bodyFontFamily, this.getThemeFontFamily(), '', true),
      bodyFontSize: this.properties.bodyFontSize || '14px',
      bodyFontStyle: this.properties.bodyFontStyle || 'normal',
      bodyFontBold: this.properties.bodyFontBold === true,
      bodyTextAlign: this.properties.bodyTextAlign || 'left',
      dateDisplayFormat: this.properties.dateDisplayFormat || 'mdy',
      dateCustomFormat: this.properties.dateCustomFormat || '',
      dateCustomFormatCase: this.properties.dateCustomFormatCase || 'default',
      timeDisplayFormat: this.properties.timeDisplayFormat || '24hour',
      timeMinuteIncrement: [1, 5, 10, 15].indexOf(parseInt(String(this.properties.timeMinuteIncrement || '5'), 10)) >= 0
        ? parseInt(String(this.properties.timeMinuteIncrement || '5'), 10) : 5,
      timeCustomFormat: this.properties.timeCustomFormat || '',
      timeCustomFormatCase: this.properties.timeCustomFormatCase || 'default',
      selectedTextColor: this.resolveAppearanceValue(this.properties.selectedTextColor, this.getThemeColor('primaryButtonText', 'white'), ''),
      selectedBackgroundColor: this.resolveAppearanceValue(this.properties.selectedBackgroundColor, this.getThemeColor('primaryButtonBackground', 'themePrimary'), ''),
      selectedFontStyle: this.properties.selectedFontStyle || 'normal',
      selectedFontBold: this.properties.selectedFontBold === true,
      headerTextColor: this.resolveAppearanceValue(this.properties.headerTextColor, this.getThemeColor('bodyText', 'neutralPrimary'), ''),
      headerBackgroundColor: this.resolveAppearanceValue(this.properties.headerBackgroundColor, this.getThemeColor('bodyBackgroundChecked', 'neutralLighter'), ''),
      headerFontFamily: this.resolveAppearanceValue(this.properties.headerFontFamily, this.getThemeFontFamily(), '', true),
      headerFontSize: this.properties.headerFontSize || '14px',
      headerFontStyle: this.properties.headerFontStyle || 'normal',
      headerFontBold: this.properties.headerFontBold === true,
      headerTextAlign: this.properties.headerTextAlign || 'left',
      tableBackgroundColor: this.resolveAppearanceValue(this.properties.tableBackgroundColor, this.getThemeColor('bodyBackground', 'white'), '#ffffff'),
      tableBorderColor: this.resolveAppearanceValue(this.properties.tableBorderColor, this.getThemeColor('bodyDivider', 'neutralLight'), '#cccccc'),
      tableBorderWidth: this.properties.tableBorderWidth || '1px',
      tableCornerStyle: this.properties.tableCornerStyle || 'square',
      tableCornerRadius: typeof this.properties.tableCornerRadius === 'number' ? this.properties.tableCornerRadius : 0,
      tableRowLineWidth: typeof this.properties.tableRowLineWidth === 'number' ? this.properties.tableRowLineWidth : 1,
      cornerStyle: this.properties.cornerStyle || 'square',
      cornerRadius: typeof this.properties.cornerRadius === 'number' ? this.properties.cornerRadius : 12,
      alternateRowShading: this.properties.alternateRowShading === true,
      alternateRowShadingColor: this.resolveAppearanceValue(this.properties.alternateRowShadingColor, this.getThemeColor('listItemBackgroundHovered', 'neutralLighterAlt'), '#f9f9f9'),
      buttonTextColor: this.resolveAppearanceValue(this.properties.buttonTextColor, this.getThemeColor('buttonText', 'neutralPrimary'), '#000000'),
      buttonBackgroundColor: this.resolveAppearanceValue(this.properties.buttonBackgroundColor, this.getThemeColor('buttonBackground', 'neutralLighter'), '#f0f0f0'),
      buttonFontFamily: this.resolveAppearanceValue(this.properties.buttonFontFamily, this.getThemeFontFamily(), 'inherit', true),
      buttonFontSize: this.properties.buttonFontSize || '14px',
      buttonFontStyle: this.properties.buttonFontStyle || 'normal',
      buttonFontBold: this.properties.buttonFontBold === true,
      buttonCornerStyle: this.properties.buttonCornerStyle || 'square',
      buttonCornerRadius: typeof this.properties.buttonCornerRadius === 'number' ? this.properties.buttonCornerRadius : 4,
      webpartBackgroundColor: this.resolveAppearanceValue(this.properties.webpartBackgroundColor, this.getThemeColor('bodyBackground', 'white'), 'transparent'),
      webpartBorderColor: this.resolveAppearanceValue(this.properties.webpartBorderColor, this.getThemeColor('bodyDivider', 'neutralLight'), '#ccc'),
      webpartBorderWidth: this.properties.webpartBorderWidth || 0,
      filterJson: this.properties.filterJson || '',
      externalFilterJson: this._externalSearchFilterJson,
      externalSearchExecutionMode: this._externalSearchExecutionMode,
      conditionalStyleJson: this.properties.conditionalStyleJson || '',
      onSelectionChange: (itemId: number, mode: string) => this.handleSelectionChange(itemId, mode),
      navigationTargetInstanceId: this.properties.navigationTargetInstanceId || '',
      onNavigateToTarget: () => navigateToPageTarget(this.domElement.ownerDocument,
        this.properties.navigationTargetInstanceId || '', this.context.instanceId),
      onFilteredCountChange: (count: number) => this.handleFilteredCountChange(count)
    });

    ReactDom.render(element, this.domElement);
  }

  protected onThemeChanged(currentTheme: any): void {
    this._currentTheme = currentTheme;
    if (this.renderedOnce) {
      this.render();
    }
  }

  protected onInit(): Promise<void> {
    return this.ensureDefaultInstanceName().then(() => this.initializeControl()).catch((error) => {
      console.error('[GridControlWebPart] Initialization failed.', error);
      throw error;
    });
  }

  private ensureDefaultInstanceName(): Promise<boolean> {
    return ensureInstanceName(this.properties, 'GridControl', this.context, this.domElement, () => this.displayMode).then((changed) => {
      if (changed) {
        this.notifyDynamicData('instanceName');
        this.notifyDynamicSourceChanged();
        this.context.propertyPane.refresh();
      }
      return changed;
    });
  }

  protected onDisplayModeChanged(oldDisplayMode: DisplayMode): void {
    this.ensureDefaultInstanceName().then((changed) => { if (changed) { this.render(); } })
      .catch((error) => console.error('[GridControlWebPart] Default name allocation failed.', error));
  }

  private initializeControl(): Promise<void> {
    this.logDiagnostic('onInit started. listName=' + String(this.properties.listName || '(none)'));
    this.properties.linkTargetIdParam = normalizeQueryParamName(this.properties.linkTargetIdParam, 'itemid');
    this.initializeDynamicDataSource();
    this.discoverSearchSources();

    return Promise.all([this.loadLists(), this.loadSitePages(), this.loadSiteGroups()]).then(() => {
      this.logDiagnostic('List metadata loaded. Count=' + String(this._lists.length));
      if (this.properties.listName) {
        this.logDiagnostic('Loading views for configured list: ' + String(this.properties.listName));
        return this.loadViews(this.properties.listName).then(() => {
          return this.loadListFields(this.properties.listName).then(() => {
            if ((!this.properties.viewColumns || this.properties.viewColumns.length === 0) && this.properties.viewId) {
              return this.loadViewColumns(this.properties.listName, this.properties.viewId);
            }
            return Promise.resolve();
          });
        });
      }
      return Promise.resolve();
    });
  }

  private getNavigationTargetOptions(): IDropdownOption[] {
    var options: IDropdownOption[] = [{ key: '', text: strings.PropNavigationNone }];
    var selected = this.properties.navigationTargetInstanceId || '';
    var selectedId = selected.replace(/[{}]/g, '').toLowerCase();
    getPageNavigationTargets(this.domElement.ownerDocument, this.context.instanceId).forEach(function(target) {
      var key = target.instanceId === selectedId || target.aliases.indexOf(selectedId) >= 0 ? selected : target.instanceId;
      options.push({ key: key, text: target.title + ' (' + key + ')' });
    });
    if (selected && !options.some(function(option) { return option.key === selected; })) {
      options.push({ key: selected, text: strings.PropNavigationUnavailable + ' (' + selected + ')' });
    }
    return options;
  }

  protected onPropertyPaneConfigurationStart(): void {
    this.logDiagnostic('Property pane opened. listName=' + String(this.properties.listName || '(none)'));
    if (this._lists.length === 0) {
      this.loadLists();
    }
    if (this._sitePages.length === 0) {
      this.loadSitePages();
    }
    if (this._siteGroups.length === 0) {
      this.loadSiteGroups();
    }
    if (this.properties.listName && this._views.length === 0) {
      this.loadViews(this.properties.listName);
    }
    if (this.properties.listName && this._listFields.length === 0) {
      this.loadListFields(this.properties.listName);
    }
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    this.logDiagnostic('Property changed: ' + propertyPath + ', old=' + String(oldValue) + ', new=' + String(newValue));
    if (propertyPath === 'libraryLoadingMode' && oldValue !== newValue) {
      if (newValue === 'folder') { this.properties.matchingDocumentFolders = false; }
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      this.context.propertyPane.refresh();
      this.render();
      return;
    }
    if (propertyPath === 'instanceName' && oldValue !== newValue) {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      delete this.properties.instanceNameGeneratedFor;
      this.ensureDefaultInstanceName().catch((error) => console.error('[GridControlWebPart] Default name allocation failed.', error));
      this.notifyDynamicData('instanceName');
      this.notifyDynamicSourceChanged();
      return;
    }

    if (propertyPath === 'listName' && oldValue !== newValue) {
      this.properties.viewId = '';
      this.properties.viewColumns = [];
      this.properties.gridSchemaJson = '';
      this.properties.filterDesignerField = '';
      this.properties.conditionalStyleApplyField = '';
      this.properties.conditionalStyleConditionField = '';
      this._views = [];
      this._listFields = [];
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      if (newValue) {
        this.loadViews(String(newValue));
        this.loadListFields(String(newValue));
      }
      this.notifyDynamicData('listName');
      this.notifyDynamicSourceChanged();
      return;
    }

    if (propertyPath === 'viewId' && oldValue !== newValue) {
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      this.context.propertyPane.refresh();
      this.render();
      return;
    }

    if (
      propertyPath === 'filterDesignerField'
      || propertyPath === 'filterDesignerOperator'
      || propertyPath === 'filterDesignerLogical'
      || propertyPath === 'filterDesignerValueType'
      || propertyPath === 'filterDesignerSelectedIndex'
      || propertyPath === 'filterDesignerLookupPick'
      || propertyPath === 'conditionalStyleScope'
      || propertyPath === 'conditionalStyleApplyField'
      || propertyPath === 'conditionalStyleConditionField'
      || propertyPath === 'conditionalStyleConditionOperator'
      || propertyPath === 'conditionalStyleConditionLogical'
      || propertyPath === 'conditionalStyleConditionValueType'
      || propertyPath === 'conditionalStyleEnabled'
      || propertyPath === 'conditionalStylePriority'
      || propertyPath === 'conditionalStyleCornerStyle'
      || propertyPath === 'conditionalStyleSelectedIndex'
      || propertyPath === 'conditionalStyleLookupPick'
      || propertyPath === 'dateDisplayFormat'
      || propertyPath === 'timeDisplayFormat'
    ) {
      if (propertyPath === 'filterDesignerField') {
        this.properties.filterDesignerValue = '';
        this._filterLookupItemOptions = [];
        this.properties.filterDesignerLookupPick = '';
        this._filterLookupMessage = '';
      }
      if (propertyPath === 'filterDesignerValueType') {
        this.properties.filterDesignerValue = '';
        this.properties.filterDesignerLookupPick = '';
      }
      if (propertyPath === 'conditionalStyleConditionField') {
        this._conditionalStyleLookupItemOptions = [];
        this.properties.conditionalStyleLookupPick = '';
        this._conditionalStyleLookupMessage = '';
      }
      super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
      if ((propertyPath === 'filterDesignerField' || propertyPath === 'filterDesignerValueType')
        && this.properties.filterDesignerValueType !== 'expression' && this.isLookupTypeField(this.properties.filterDesignerField)) {
        this.handleLoadFilterLookupItems();
      }
      if ((propertyPath === 'conditionalStyleConditionField' || propertyPath === 'conditionalStyleConditionValueType')
        && this.properties.conditionalStyleConditionValueType !== 'expression' && this.isLookupTypeField(this.properties.conditionalStyleConditionField)) {
        this.handleLoadConditionalStyleLookupItems();
      }
      if (propertyPath === 'filterDesignerLookupPick') {
        this.properties.filterDesignerValue = String(newValue || '');
        this._filterLookupMessage = newValue ? 'Selected item ID ' + String(newValue) + '.' : '';
      }
      if (propertyPath === 'conditionalStyleLookupPick') {
        this.properties.conditionalStyleConditionValue = String(newValue || '');
      }
      this.context.propertyPane.refresh();
      return;
    }

    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
  }

  private async loadListFields(listName: string): Promise<void> {
    if (!listName) {
      this._listFields = [];
      this._fieldTypeByInternalName = {};
      this._fieldDisplayFormatByInternalName = {};
      this._fieldChoicesByInternalName = {};
      this._fieldLookupListByInternalName = {};
      this._fieldLookupValueByInternalName = {};
      this.context.propertyPane.refresh();
      return;
    }

    try {
      var endpoint = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '')
        + "/_api/web/lists/getByTitle('" + escapeODataText(listName) + "')/fields?$select=InternalName,Title,TypeAsString,DisplayFormat,LookupList,LookupField,Choices,Hidden,ReadOnlyField,Sealed&$filter=Hidden eq false and ((ReadOnlyField eq false and Sealed eq false) or InternalName eq 'ID' or InternalName eq 'Created' or InternalName eq 'Modified')";
      var data = await this.getJsonWithAcceptFallback(endpoint);
      var fields = data && data.value ? data.value : [];
      if (!fields || fields.length === 0) {
        fields = data && data.d && data.d.results ? data.d.results : [];
      }

      this._fieldTypeByInternalName = {};
      this._fieldDisplayFormatByInternalName = {};
      this._fieldChoicesByInternalName = {};
      this._fieldLookupListByInternalName = {};
      this._fieldLookupValueByInternalName = {};
      fields.forEach((field: any) => {
        var fieldInternalName = String(field.InternalName || '');
        if (!fieldInternalName) { return; }
        this._fieldTypeByInternalName[fieldInternalName] = String(field.TypeAsString || '').toLowerCase();
        this._fieldLookupValueByInternalName[fieldInternalName] = String(field.LookupField || 'Title');
        if (field.DisplayFormat !== undefined && field.DisplayFormat !== null) {
          this._fieldDisplayFormatByInternalName[fieldInternalName] = Number(field.DisplayFormat);
        }
        var rawChoices = field.Choices;
        this._fieldChoicesByInternalName[fieldInternalName] = Array.isArray(rawChoices)
          ? rawChoices.map(function(choice: any) { return String(choice); })
          : (rawChoices && Array.isArray(rawChoices.results) ? rawChoices.results.map(function(choice: any) { return String(choice); }) : []);
        var lookupListId = field.LookupList ? String(field.LookupList).replace(/[{}]/g, '') : '';
        if (lookupListId) {
          this._fieldLookupListByInternalName[fieldInternalName] = lookupListId;
        }
      });

      this._listFields = fields.map(function(field: any) {
        var internalName = String(field.InternalName || '');
        var title = String(field.Title || internalName);
        return {
          key: internalName,
          text: title + (title !== internalName ? ' (' + internalName + ')' : '')
        };
      }).sort(function(a: IDropdownOption, b: IDropdownOption) {
        return String(a.text).localeCompare(String(b.text));
      });

      if (this.properties.filterDesignerValueType !== 'expression' && this.isLookupTypeField(this.properties.filterDesignerField)) {
        this.handleLoadFilterLookupItems();
      }
      if (this.properties.conditionalStyleConditionValueType !== 'expression' && this.isLookupTypeField(this.properties.conditionalStyleConditionField)) {
        this.handleLoadConditionalStyleLookupItems();
      }
      this.context.propertyPane.refresh();
    } catch (error) {
      this._listFields = [];
      this._fieldTypeByInternalName = {};
      this._fieldChoicesByInternalName = {};
      this._fieldLookupListByInternalName = {};
      this._fieldLookupValueByInternalName = {};
      this.context.propertyPane.refresh();
      this.logDiagnostic('Failed to load fields for list "' + listName + '": ' + (error && error.message ? error.message : String(error)));
    }
  }

  private isLookupTypeField(internalName: string): boolean {
    var typeName = this._fieldTypeByInternalName[internalName || ''];
    return typeName === 'lookup' || typeName === 'lookupmulti' || typeName === 'user' || typeName === 'usermulti';
  }

  private supportsFilterFieldValue(internalName: string): boolean {
    var typeName = String(this._fieldTypeByInternalName[internalName || ''] || '').toLowerCase();
    return typeName === 'choice' || typeName === 'multichoice' || this.isLookupTypeField(internalName);
  }

  private isMultiFilterField(internalName: string): boolean {
    var typeName = String(this._fieldTypeByInternalName[internalName || ''] || '').toLowerCase();
    return typeName === 'multichoice' || typeName === 'lookupmulti' || typeName === 'usermulti';
  }

  private getSelectedFilterFieldValues(): string[] {
    var rawValue = String(this.properties.filterDesignerValue || '').trim();
    if (!rawValue) { return []; }
    try {
      var parsed = JSON.parse(rawValue);
      return Array.isArray(parsed) ? parsed.map(function(value: any) { return String(value); }) : [String(parsed)];
    } catch (_parseError) { return [rawValue]; }
  }

  private supportsRuleValuePicker(fieldName: string): boolean {
    var typeName = this._fieldTypeByInternalName[fieldName || ''];
    return (this._fieldChoicesByInternalName[fieldName || ''] || []).length > 0
      || ['datetime', 'boolean', 'number', 'currency', 'integer', 'counter'].indexOf(typeName) >= 0;
  }

  private createRuleValuePicker(fieldName: string, valueProperty: 'filterDesignerValue' | 'conditionalStyleConditionValue'): any {
    return PropertyPaneCustomField({
      key: valueProperty + 'TypedValuePicker',
      onRender: (domElement: HTMLElement): void => {
        while (domElement.firstChild) { domElement.removeChild(domElement.firstChild); }
        var typeName = this._fieldTypeByInternalName[fieldName];
        var inputType = typeName === 'datetime'
          ? (this._fieldDisplayFormatByInternalName[fieldName] === 0 ? 'date' : 'datetime-local')
          : (['number', 'currency', 'integer', 'counter'].indexOf(typeName) >= 0 ? 'number' : '');
        var currentValue = this.properties[valueProperty] || '';
        var label = document.createElement('label');
        label.style.display = 'block';
        label.style.marginBottom = '8px';
        label.appendChild(document.createTextNode(inputType
          ? strings.PropFilterDesignerTypedValueLabel
          : (typeName === 'boolean' ? strings.PropFilterDesignerBooleanValueLabel : strings.PropFilterDesignerChoiceValueLabel)));
        if (inputType) {
          var input = document.createElement('input');
          input.type = inputType;
          input.style.display = 'block';
          input.style.width = '100%';
          input.style.boxSizing = 'border-box';
          input.style.minHeight = '32px';
          input.step = typeName === 'integer' || typeName === 'counter' ? '1' : 'any';
          input.value = inputType === 'date' ? currentValue.substring(0, 10) : currentValue;
          input.addEventListener('change', () => {
            this.properties[valueProperty] = input.value;
            this.context.propertyPane.refresh();
          });
          label.appendChild(input);
          domElement.appendChild(label);
          return;
        }
        var select = document.createElement('select');
        select.style.display = 'block';
        select.style.width = '100%';
        select.style.minHeight = '32px';
        var placeholder = document.createElement('option');
        placeholder.value = '';
        placeholder.textContent = typeName === 'boolean' ? strings.PropFilterDesignerBooleanValueLabel : strings.PropFilterDesignerChoiceValueLabel;
        placeholder.disabled = true;
        select.appendChild(placeholder);
        var choices = typeName === 'boolean'
          ? [strings.RuntimeBooleanYes, strings.RuntimeBooleanNo] : (this._fieldChoicesByInternalName[fieldName] || []);
        choices.forEach((choice: string) => {
          var option = document.createElement('option');
          option.value = choice;
          option.textContent = choice;
          select.appendChild(option);
        });
        select.value = choices.indexOf(currentValue) >= 0 ? currentValue : '';
        select.addEventListener('change', () => {
          this.properties[valueProperty] = select.value;
          this.context.propertyPane.refresh();
        });
        label.appendChild(select);
        domElement.appendChild(label);
      }
    });
  }

  private createFilterMultiValuePicker(options: IDropdownOption[]): any {
    return PropertyPaneCustomField({
      key: 'filterDesignerFieldValueMultiPicker',
      onRender: (domElement: HTMLElement): void => {
        while (domElement.firstChild) { domElement.removeChild(domElement.firstChild); }
        var selected = this.getSelectedFilterFieldValues();
        options.forEach((option: IDropdownOption) => {
          var value = String(option.key);
          var label = document.createElement('label');
          label.style.display = 'block';
          label.style.marginBottom = '6px';
          var checkbox = document.createElement('input');
          checkbox.type = 'checkbox';
          checkbox.checked = selected.indexOf(value) >= 0;
          checkbox.style.marginRight = '6px';
          checkbox.addEventListener('change', () => {
            var nextValues = this.getSelectedFilterFieldValues();
            var index = nextValues.indexOf(value);
            if (checkbox.checked && index < 0) { nextValues.push(value); }
            if (!checkbox.checked && index >= 0) { nextValues.splice(index, 1); }
            this.properties.filterDesignerValue = JSON.stringify(nextValues);
          });
          label.appendChild(checkbox);
          label.appendChild(document.createTextNode(option.text));
          domElement.appendChild(label);
        });
      }
    });
  }

  private async loadLookupListItems(fieldName: string): Promise<IDropdownOption[]> {
    var typeName = this._fieldTypeByInternalName[fieldName];
    var isPerson = typeName === 'user' || typeName === 'usermulti';
    var lookupField = this._fieldLookupValueByInternalName[fieldName] || 'Title';
    lookupField = /^[A-Za-z0-9_]+$/.test(lookupField) ? lookupField : 'Title';
    var listId = this._fieldLookupListByInternalName[fieldName];
    if (!isPerson && !listId) {
      throw new Error(strings.PropFilterDesignerOptionsLoadFailed);
    }
    var listSegment = /^[0-9a-fA-F-]{36}$/.test(listId || '')
      ? "lists(guid'" + listId + "')" : "lists/getByTitle('" + escapeODataText(listId || '') + "')";
    var webUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
    var url = isPerson
      ? webUrl + '/_api/web/siteusers?$select=Id,Title,Email,PrincipalType&$top=5000'
      : webUrl + '/_api/web/' + listSegment + '/items?$select=' + encodeURIComponent('Id,' + lookupField) + '&$top=5000';
    var options: IDropdownOption[] = [];
    while (url) {
      var data = await this.getJsonWithAcceptFallback(url);
      var items = data && data.value ? data.value : (data && data.d && data.d.results ? data.d.results : []);
      options = options.concat(items.filter(function(item: any) {
        return item && Number(item.Id) > 0 && (!isPerson || Number(item.PrincipalType) > 0);
      }).map(function(item: any) {
        var title = String((isPerson ? item.Title || item.Email : item[lookupField]) || item.Id);
        return { key: String(item.Id), text: title + ' (ID: ' + item.Id + ')' };
      }));
      url = String(data && (data['@odata.nextLink'] || data['odata.nextLink'] || (data.d && data.d.__next)) || '');
    }
    return options.sort(function(left: IDropdownOption, right: IDropdownOption) { return left.text.localeCompare(right.text); });
  }

  private async handleLoadFilterLookupItems(): Promise<void> {
    var sequence = ++this._filterLookupLoadSequence;
    var fieldName = String(this.properties.filterDesignerField || '');
    var listName = this.properties.listName;
    this._filterLookupItemOptions = [];
    this._filterLookupMessage = strings.PropFilterDesignerOptionsLoading;
    this.context.propertyPane.refresh();
    try {
      var options = await this.loadLookupListItems(fieldName);
      if (sequence !== this._filterLookupLoadSequence || this.properties.filterDesignerField !== fieldName || this.properties.listName !== listName) { return; }
      this._filterLookupItemOptions = options;
      this._filterLookupMessage = options.length > 0 ? strings.PropFilterDesignerReferenceHelp : strings.PropFilterDesignerOptionsEmpty;
    } catch (error) {
      console.error('[GridControlWebPart] Failed to load rule values for ' + fieldName + '.', error);
      if (sequence !== this._filterLookupLoadSequence || this.properties.filterDesignerField !== fieldName || this.properties.listName !== listName) { return; }
      this._filterLookupMessage = strings.PropFilterDesignerOptionsLoadFailed + ' ' + String(error && error.message || error);
    }
    this.context.propertyPane.refresh();
  }

  private handleApplyFilterLookupPick(): void {
    var picked = String(this.properties.filterDesignerLookupPick || '');
    if (!picked) {
      this._filterLookupMessage = 'Select an item from the dropdown before applying.';
      this.context.propertyPane.refresh();
      return;
    }

    this.properties.filterDesignerValue = picked;
    this._filterLookupMessage = 'Applied "' + picked + '" to the filter value.';
    this.context.propertyPane.refresh();
  }

  private async handleLoadConditionalStyleLookupItems(): Promise<void> {
    var sequence = ++this._conditionalStyleLookupLoadSequence;
    var fieldName = String(this.properties.conditionalStyleConditionField || '');
    var listName = this.properties.listName;
    this._conditionalStyleLookupItemOptions = [];
    this._conditionalStyleLookupMessage = strings.PropFilterDesignerOptionsLoading;
    this.context.propertyPane.refresh();
    try {
      var options = await this.loadLookupListItems(fieldName);
      if (sequence !== this._conditionalStyleLookupLoadSequence || this.properties.conditionalStyleConditionField !== fieldName || this.properties.listName !== listName) { return; }
      this._conditionalStyleLookupItemOptions = options;
      this._conditionalStyleLookupMessage = options.length > 0 ? strings.PropFilterDesignerReferenceHelp : strings.PropFilterDesignerOptionsEmpty;
    } catch (error) {
      console.error('[GridControlWebPart] Failed to load rule values for ' + fieldName + '.', error);
      if (sequence !== this._conditionalStyleLookupLoadSequence || this.properties.conditionalStyleConditionField !== fieldName || this.properties.listName !== listName) { return; }
      this._conditionalStyleLookupMessage = strings.PropFilterDesignerOptionsLoadFailed + ' ' + String(error && error.message || error);
    }
    this.context.propertyPane.refresh();
  }

  private handleApplyConditionalStyleLookupPick(): void {
    var picked = String(this.properties.conditionalStyleLookupPick || '');
    if (!picked) {
      this._conditionalStyleLookupMessage = 'Select an item from the results before applying.';
      this.context.propertyPane.refresh();
      return;
    }

    this.properties.conditionalStyleConditionValue = picked;
    this._conditionalStyleLookupMessage = 'Applied "' + picked + '" to the condition value.';
    this.context.propertyPane.refresh();
  }

  private createPropertyPanePageTitle(key: string, title: string): any {
    return PropertyPaneCustomField({
      key: key,
      onRender: function(domElement: HTMLElement): void {
        domElement.textContent = title;
        domElement.style.fontSize = '20px';
        domElement.style.fontWeight = '600';
        domElement.style.lineHeight = '28px';
        domElement.style.marginBottom = '12px';
      }
    });
  }

  private createFilterExpressionHelpField(): any {
    var isExpanded = this._showFilterExpressionHelp;
    return PropertyPaneCustomField({
      key: 'filterExpressionHelp-' + String(isExpanded),
      onRender: (domElement: HTMLElement): void => {
        domElement.innerHTML = '';

        var button = document.createElement('button');
        button.type = 'button';
        button.title = isExpanded ? strings.PropFilterDesignerExpressionHelpHide : strings.PropFilterDesignerExpressionHelpShow;
        button.setAttribute('aria-label', button.title);
        button.setAttribute('aria-expanded', String(isExpanded));
        button.style.background = 'transparent';
        button.style.border = '0';
        button.style.color = '#0078d4';
        button.style.cursor = 'pointer';
        button.style.padding = '2px';

        var icon = document.createElement('span');
        icon.className = 'ms-Icon ms-Icon--Info';
        icon.setAttribute('aria-hidden', 'true');
        button.appendChild(icon);
        button.onclick = () => {
          this._showFilterExpressionHelp = !this._showFilterExpressionHelp;
          this.context.propertyPane.refresh();
        };
        domElement.appendChild(button);

        if (isExpanded) {
          var help = document.createElement('div');
          help.textContent = strings.PropFilterDesignerExpressionHelp;
          help.style.fontSize = '12px';
          help.style.lineHeight = '18px';
          help.style.marginTop = '4px';
          domElement.appendChild(help);
        }
      }
    });
  }

  private createConditionalStyleExpressionHelpField(): any {
    var isExpanded = this._showConditionalStyleExpressionHelp;
    return PropertyPaneCustomField({
      key: 'conditionalStyleExpressionHelp-' + String(isExpanded),
      onRender: (domElement: HTMLElement): void => {
        domElement.innerHTML = '';
        var button = document.createElement('button');
        button.type = 'button';
        button.title = isExpanded ? strings.PropFilterDesignerExpressionHelpHide : strings.PropFilterDesignerExpressionHelpShow;
        button.setAttribute('aria-label', button.title);
        button.setAttribute('aria-expanded', String(isExpanded));
        button.style.background = 'transparent';
        button.style.border = '0';
        button.style.color = '#0078d4';
        button.style.cursor = 'pointer';
        button.style.padding = '2px';
        var icon = document.createElement('span');
        icon.className = 'ms-Icon ms-Icon--Info';
        icon.setAttribute('aria-hidden', 'true');
        button.appendChild(icon);
        button.onclick = () => {
          this._showConditionalStyleExpressionHelp = !this._showConditionalStyleExpressionHelp;
          this.context.propertyPane.refresh();
        };
        domElement.appendChild(button);
        if (isExpanded) {
          var help = document.createElement('div');
          help.textContent = strings.PropFilterDesignerExpressionHelp;
          help.style.fontSize = '12px';
          help.style.lineHeight = '18px';
          help.style.marginTop = '4px';
          domElement.appendChild(help);
        }
      }
    });
  }

  private handleColorPropertyChange(propertyPath: string, oldValue: any, newValue: any): void {
    this.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    this.context.propertyPane.refresh();
    this.render();
  }

  protected onDispose(): void {
    this._filterLookupLoadSequence += 1;
    this._conditionalStyleLookupLoadSequence += 1;
    this.unregisterSearchSources();
    releaseOptionalFullWidth(this.domElement.ownerDocument, this.context.instanceId);
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  private getSearchMetadata(): any {
    return {
      instanceId: this.context.instanceId,
      instanceName: String(this.properties.instanceName || '').trim() || strings.DynamicSourceTitle,
      controlType: 'grid',
      listName: String(this.properties.listName || ''),
      serverSearchSupported: true,
      fields: this._listFields.map((option: IDropdownOption) => {
        var internalName = String(option.key || '');
        return {
          internalName: internalName,
          title: String(option.text || internalName),
          typeAsString: this._fieldTypeByInternalName[internalName] || this._fieldTypeByInternalName[internalName.toLowerCase()] || 'Text',
          dateOnly: this._fieldDisplayFormatByInternalName[internalName] === 0
            || this._fieldDisplayFormatByInternalName[internalName.toLowerCase()] === 0,
          choices: this._fieldChoicesByInternalName[internalName] || this._fieldChoicesByInternalName[internalName.toLowerCase()] || [],
          lookupList: this._fieldLookupListByInternalName[internalName] || this._fieldLookupListByInternalName[internalName.toLowerCase()] || ''
        };
      })
    };
  }

  private discoverSearchSources(): void {
    var provider = (this.context as any).dynamicDataProvider || (this.context as any)._dynamicDataProvider;
    if (!provider || !provider.getAvailableSources) { return; }
    var sources = provider.getAvailableSources() || [];
    for (var index = 0; index < sources.length; index += 1) {
      var source = sources[index];
      var alias = String(source && source.metadata && source.metadata.alias || '').toLowerCase();
      var sourceId = String(source && source.id || '');
      if (alias !== 'searchcontrolwebpart' || !sourceId || this._searchSourceHandlers[sourceId]) { continue; }
      var handler = this.createSearchSourceHandler(source);
      this._searchSourceHandlers[sourceId] = handler;
      if (provider.registerSourceChanged) {
        provider.registerSourceChanged(sourceId, handler);
      }
      this.applySearchSource(source);
    }
    this._searchSourceDiscoveryAttempts += 1;
    this._searchSourceDiscoveryTimer = window.setTimeout(() => this.discoverSearchSources(), 1000);
  }

  private createSearchSourceHandler(source: any): () => void {
    return () => this.applySearchSource(source);
  }

  private applySearchSource(source: any): void {
    try {
      var state = source && source.getPropertyValue ? source.getPropertyValue('searchState') : undefined;
      if (!state || String(state.targetInstanceId || '').toLowerCase() !== String(this.context.instanceId || '').toLowerCase()) {
        return;
      }
      var nextFilter = String(state.filterJson || '');
      var nextExecutionMode = state.executionMode === 'server' ? 'server' : 'local';
      if (nextFilter === this._externalSearchFilterJson
        && nextExecutionMode === this._externalSearchExecutionMode) { return; }
      this._externalSearchFilterJson = nextFilter;
      this._externalSearchExecutionMode = nextExecutionMode;
      this.logDiagnostic('Applied Search Control filter from source ' + String(source.id || '')
        + ' using ' + nextExecutionMode + ' execution.');
      this.render();
    } catch (error) {
      console.error('[GridControlWebPart] Failed to apply Search Control Dynamic Data.', error);
    }
  }

  private unregisterSearchSources(): void {
    if (this._searchSourceDiscoveryTimer) {
      window.clearTimeout(this._searchSourceDiscoveryTimer);
      this._searchSourceDiscoveryTimer = 0;
    }
    var provider = (this.context as any).dynamicDataProvider || (this.context as any)._dynamicDataProvider;
    var sourceId: string;
    for (sourceId in this._searchSourceHandlers) {
      if (Object.prototype.hasOwnProperty.call(this._searchSourceHandlers, sourceId)
        && provider && provider.unregisterSourceChanged) {
        provider.unregisterSourceChanged(sourceId, this._searchSourceHandlers[sourceId]);
      }
    }
    this._searchSourceHandlers = {};
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    var fontFamilyOptions = this.getFontFamilyOptions();
    var fontStyleOptions = this.getFontStyleOptions();
    var fullVersionLabel = 'Version: ' + this.getWebPartVersion();
    var filterFieldOptions = this._listFields.length > 0 ? this._listFields : [{ key: '', text: strings.PropFilterDesignerFieldNone }];
    var filterConditionOptions: IDropdownOption[] = [{ key: '', text: strings.PropFilterDesignerExistingNone }];
    var conditionalStyleFieldOptions = this._listFields.length > 0 ? this._listFields : [{ key: '', text: strings.PropConditionalStyleFieldNone }];
    var conditionalStyleConditionOptions: IDropdownOption[] = [{ key: '', text: strings.PropConditionalStyleExistingNone }];
    var conditionalStyleRuleSummaryText = strings.PropConditionalStyleSummaryNone;
    var securityGroupOptions: IDropdownOption[] = [{ key: '', text: strings.PropSecurityGroupEveryone }];
    securityGroupOptions = securityGroupOptions.concat(this._siteGroups);

    try {
      var existingConditions = this.parseFilterJsonArray(this.properties.filterJson);
      if (existingConditions.length > 0) {
        filterConditionOptions = existingConditions.map(function(condition: any, index: number) {
          var field = String((condition && condition.field) || '(field)');
          var operator = String((condition && condition.operator) || 'contains').toLowerCase();
          var logical = String((condition && condition.logical) || 'and').toUpperCase();
          var valueType = String((condition && condition.valueType) || 'static').toLowerCase();
          var value = condition && condition.value !== undefined ? String(condition.value) : '';
          var logicalPrefix = index === 0 ? '' : logical + ' ';
          return {
            key: String(index),
            text: '#' + String(index + 1) + ': ' + logicalPrefix + field + ' ' + operator + ' ' + (valueType === 'expression' ? '[' + value + ']' : value)
          };
        });
      }
    } catch (_parseFilterError) {
      filterConditionOptions = [{ key: '', text: strings.PropFilterDesignerExistingNone }];
    }

    try {
      var existingConditionalStyles = this.parseConditionalStyleJsonArray(this.properties.conditionalStyleJson);
      if (existingConditionalStyles.length > 0) {
        conditionalStyleConditionOptions = existingConditionalStyles.map(function(condition: any, index: number) {
          var rule = String((condition && condition.rule) || '(rule)');
          var enabled = condition && condition.enabled !== false;
          var priority = parseInt(String(condition && condition.priority !== undefined ? condition.priority : '100'), 10);
          var scope = String((condition && condition.scope) || 'row').toLowerCase();
          var applyField = String((condition && condition.applyField) || '');
          var field = String((condition && condition.conditionField) || '(field)');
          var operator = String((condition && condition.operator) || 'contains').toLowerCase();
          var logical = String((condition && condition.logical) || 'and').toUpperCase();
          var valueType = String((condition && condition.valueType) || 'static').toLowerCase();
          var value = condition && condition.value !== undefined ? String(condition.value) : '';
          var scopeInfo = scope === 'column' ? ' -> ' + (applyField || '(column)') : ' -> row';
          var statusInfo = enabled ? 'enabled' : 'disabled';
          var priorityInfo = isNaN(priority) ? 'P100' : ('P' + String(priority));
          var logicalPrefix = index === 0 ? '' : logical + ' ';
          return {
            key: String(index),
            text: '#' + String(index + 1) + ': [' + priorityInfo + '|' + statusInfo + '] ' + rule + scopeInfo + ' | ' + logicalPrefix + field + ' ' + operator + ' ' + (valueType === 'expression' ? '[' + value + ']' : value)
          };
        });

        var groupedSummaries: { [ruleName: string]: { name: string; enabled: boolean; priority: number; scope: string; applyField: string; count: number; firstIndex: number; } } = {};
        var groupedOrder: string[] = [];
        for (var summaryIndex = 0; summaryIndex < existingConditionalStyles.length; summaryIndex += 1) {
          var summaryCondition = existingConditionalStyles[summaryIndex] || {};
          var summaryRuleName = String(summaryCondition.rule || '(rule)').trim() || '(rule)';
          if (!groupedSummaries[summaryRuleName]) {
            groupedSummaries[summaryRuleName] = {
              name: summaryRuleName,
              enabled: summaryCondition.enabled !== false,
              priority: parseInt(String(summaryCondition.priority !== undefined ? summaryCondition.priority : '100'), 10),
              scope: String(summaryCondition.scope || 'row').toLowerCase(),
              applyField: String(summaryCondition.applyField || ''),
              count: 0,
              firstIndex: summaryIndex
            };
            groupedOrder.push(summaryRuleName);
          }

          groupedSummaries[summaryRuleName].count += 1;
        }

        var groupedItems = groupedOrder.map(function(ruleName: string) { return groupedSummaries[ruleName]; });
        groupedItems.sort(function(left: any, right: any) {
          var leftPriority = isNaN(left.priority) ? 100 : left.priority;
          var rightPriority = isNaN(right.priority) ? 100 : right.priority;
          if (leftPriority !== rightPriority) {
            return leftPriority - rightPriority;
          }

          return left.firstIndex - right.firstIndex;
        });

        conditionalStyleRuleSummaryText = groupedItems.map(function(item: any) {
          var enabledText = item.enabled ? strings.PropConditionalStyleSummaryEnabled : strings.PropConditionalStyleSummaryDisabled;
          var priorityText = strings.PropConditionalStyleSummaryPriorityPrefix + String(isNaN(item.priority) ? 100 : item.priority);
          var scopeText = item.scope === 'column'
            ? strings.PropConditionalStyleSummaryScopeColumn + ' ' + (item.applyField || '(column)')
            : strings.PropConditionalStyleSummaryScopeRow;
          var conditionText = strings.PropConditionalStyleSummaryConditionCountPrefix + String(item.count);
          return item.name + ' | ' + enabledText + ' | ' + priorityText + ' | ' + scopeText + ' | ' + conditionText;
        }).join('\n');
      }
    } catch (_parseConditionalStyleError) {
      conditionalStyleConditionOptions = [{ key: '', text: strings.PropConditionalStyleExistingNone }];
      conditionalStyleRuleSummaryText = strings.PropConditionalStyleSummaryInvalid;
    }

    var configuration: IPropertyPaneConfiguration = {
      pages: [
        {
          header: {
            description: ''
          },
          groups: [
            {
              groupName: fullVersionLabel,
              groupFields: [
                PropertyPaneLabel('propertyPaneVersionInfo', {
                  text: ' '
                })
              ]
            },
            {
              groupName: strings.PropertyGroupWebPart,
              groupFields: [
                PropertyPaneTextField('instanceName', {
                  label: strings.PropInstanceNameLabel,
                  description: strings.PropInstanceNameDescription,
                  placeholder: strings.DynamicSourceTitle,
                  value: this.properties.instanceName || ''
                })
              ]
            },
            {
              groupName: 'Appearance',
              groupFields: [
                PropertyPaneDropdown('appearanceMode', {
                  label: 'Appearance mode',
                  options: [
                    { key: 'manual', text: 'Manual styling' },
                    { key: 'siteTheme', text: 'Site theme only' },
                    { key: 'siteThemeOverrides', text: 'Site theme with overrides' }
                  ],
                  selectedKey: this.getAppearanceMode()
                })
              ]
            },
            {
              groupName: strings.PropertyPanePageGuideTitle,
              groupFields: [
                PropertyPaneLabel('propertyPanePageGuideFilters', {
                  text: strings.PropertyPanePageGuideFilters
                }),
                PropertyPaneLabel('propertyPanePageGuideStyles', {
                  text: strings.PropertyPanePageGuideStyles
                })
              ]
            },
            {
              groupName: strings.PropertyGroupData,
              groupFields: [
                PropertyPaneCheckbox('forceFullWidth', { text: 'Force Full Width' }),
                PropertyPaneDropdown('listName', {
                  label: strings.PropListLabel,
                  options: this._lists,
                  selectedKey: this.properties.listName
                }),
                PropertyPaneDropdown('viewId', {
                  label: strings.PropViewLabel,
                  options: this._views.length > 0 ? this._views : [{ key: '', text: strings.PropNoViews }],
                  selectedKey: this.properties.viewId || ''
                }),
                PropertyPaneButton('openGridDesigner', {
                  text: strings.PropGridDesignerButton,
                  buttonType: PropertyPaneButtonType.Primary,
                  disabled: !this.properties.listName,
                  onClick: this.openGridDesigner.bind(this)
                }),
                PropertyPaneLabel('gridDesignerStatus', {
                  text: this.getGridDesignerStatus()
                }),
                PropertyPaneTextField('pageSize', {
                  label: strings.PropPageSizeLabel,
                  description: strings.PropPageSizeDescription,
                  value: String(this.properties.pageSize || '')
                }),
                PropertyPaneTextField('fetchBatchSize', {
                  label: strings.PropFetchBatchSizeLabel,
                  description: strings.PropFetchBatchSizeDescription,
                  value: String(this.properties.fetchBatchSize || '')
                }),
                PropertyPaneCheckbox('showViewSelector', {
                  text: strings.PropShowViewSelectorLabel,
                  checked: this.properties.showViewSelector === true
                }),
                ...(this.properties.showViewSelector === true ? [
                  PropertyPaneCheckbox('showViewAsDropdown', {
                    text: strings.PropShowViewAsDropdownLabel,
                    checked: this.properties.showViewAsDropdown !== false
                  })
                ] : []),
                PropertyPaneCheckbox('showLinkToItem', {
                  text: strings.PropShowLinkToItemLabel,
                  checked: this.properties.showLinkToItem === true
                }),
                ...(this.properties.showLinkToItem === true ? [
                  PropertyPaneDropdown('linkTargetPageUrl', {
                    label: strings.PropLinkTargetPageUrlLabel,
                    options: this.getTargetPageOptions(),
                    selectedKey: this.properties.linkTargetPageUrl || '__defaultForm__'
                  }),
                  PropertyPaneTextField('linkTargetIdParam', {
                    label: strings.PropLinkTargetIdParamLabel,
                    placeholder: strings.PropLinkTargetIdParamPlaceholder,
                    value: this.properties.linkTargetIdParam || 'itemid'
                  }),
                  PropertyPaneCheckbox('includeReturnUrlParam', {
                    text: strings.PropIncludeReturnUrlParamLabel,
                    checked: this.properties.includeReturnUrlParam === true
                  })
                ] : [])
              ]
            },
            {
              groupName: strings.PropertyGroupNavigation,
              groupFields: [
                PropertyPaneDropdown('navigationTargetInstanceId', {
                  label: strings.PropNavigationTarget,
                  options: this.getNavigationTargetOptions(),
                  selectedKey: this.properties.navigationTargetInstanceId || ''
                }),
                PropertyPaneLabel('navigationHelp', { text: strings.PropNavigationHelp }),
                PropertyPaneButton('refreshNavigationTargets', {
                  text: strings.PropNavigationRefresh,
                  onClick: () => this.context.propertyPane.refresh()
                })
              ]
            },
            {
              groupName: strings.PropertyGroupButtons,
              groupFields: [
                PropertyPaneDropdown('libraryLoadingMode', {
                  label: strings.PropLibraryLoadingMode,
                  selectedKey: this.properties.libraryLoadingMode || (this.properties.matchingDocumentFolders === true ? 'recursive' : 'folder'),
                  options: [
                    { key: 'folder', text: strings.PropLibraryLoadingFolder },
                    { key: 'recursive', text: strings.PropLibraryLoadingRecursive }
                  ]
                }),
                PropertyPaneCheckbox('matchingDocumentFolders', {
                  text: strings.PropMatchingDocumentFolders,
                  checked: this.properties.matchingDocumentFolders === true,
                  disabled: (this.properties.libraryLoadingMode || (this.properties.matchingDocumentFolders === true ? 'recursive' : 'folder')) !== 'recursive'
                }),
                PropertyPaneLabel('matchingDocumentFoldersHelp', { text: strings.PropMatchingDocumentFoldersHelp }),
                PropertyPaneCheckbox('showRefresh', {
                  text: strings.PropShowRefreshLabel,
                  checked: this.properties.showRefresh !== false
                }),
                PropertyPaneCheckbox('showAdd', {
                  text: strings.PropShowAddLabel,
                  checked: this.properties.showAdd !== false
                }),
                PropertyPaneCheckbox('showEdit', {
                  text: strings.PropShowEditLabel,
                  checked: this.properties.showEdit !== false
                }),
                PropertyPaneCheckbox('showAddAttachments', {
                  text: strings.PropShowAddAttachmentsLabel,
                  checked: this.properties.showAddAttachments !== false
                }),
                PropertyPaneCheckbox('showDelete', {
                  text: strings.PropShowDeleteLabel,
                  checked: this.properties.showDelete !== false
                }),
                PropertyPaneCheckbox('showHistory', {
                  text: strings.PropShowHistoryLabel,
                  checked: this.properties.showHistory !== false,
                  disabled: !this.isSelectedListVersioningEnabled()
                }),
                ...(!this.isSelectedListVersioningEnabled() ? [
                  PropertyPaneLabel('showHistoryVersioningNote', {
                    text: this.properties.listName
                      ? strings.PropShowHistoryVersioningDisabledNote
                      : strings.PropShowHistorySelectListNote
                  })
                ] : []),
                PropertyPaneDropdown('actionButtonsPosition', {
                  label: strings.PropActionButtonsPositionLabel,
                  options: [
                    { key: 'beginning', text: strings.PropActionButtonsPositionBeginning },
                    { key: 'end', text: strings.PropActionButtonsPositionEnd }
                  ],
                  selectedKey: this.properties.actionButtonsPosition === 'end' ? 'end' : 'beginning'
                }),
                PropertyPaneDropdown('buttonDisplayMode', {
                  label: strings.PropButtonDisplayModeLabel,
                  options: [
                    { key: 'text', text: strings.PropButtonDisplayModeText },
                    { key: 'iconText', text: strings.PropButtonDisplayModeIconText },
                    { key: 'icon', text: strings.PropButtonDisplayModeIcon }
                  ],
                  selectedKey: this.properties.buttonDisplayMode === 'text' || this.properties.buttonDisplayMode === 'iconText'
                    ? this.properties.buttonDisplayMode : 'icon'
                })
              ]
            },
            {
              groupName: strings.PropertyGroupSecurity,
              groupFields: [
                PropertyPaneDropdown('readSecurityGroupId', {
                  label: strings.PropReadSecurityGroupLabel,
                  options: securityGroupOptions,
                  selectedKey: this.properties.readSecurityGroupId || ''
                }),
                PropertyPaneTextField('readAccessDeniedMessage', {
                  label: strings.PropReadAccessDeniedMessageLabel,
                  value: this.properties.readAccessDeniedMessage || strings.RuntimeReadAccessDenied
                }),
                PropertyPaneDropdown('editSecurityGroupId', {
                  label: strings.PropEditSecurityGroupLabel,
                  options: securityGroupOptions,
                  selectedKey: this.properties.editSecurityGroupId || ''
                }),
                PropertyPaneTextField('editAccessDeniedMessage', {
                  label: strings.PropEditAccessDeniedMessageLabel,
                  description: strings.PropEditSecurityGroupDescription,
                  value: this.properties.editAccessDeniedMessage || strings.RuntimeEditAccessDenied
                })
              ]
            },
            {
              groupName: strings.PropertyGroupBodyStyle,
              groupFields: [
                PropertyFieldColorPicker('bodyTextColor', {
                  label: strings.PropBodyTextColorLabel,
                  selectedColor: this.properties.bodyTextColor || '',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'bodyTextColorField'
                }),
                PropertyPaneDropdown('bodyFontFamily', {
                  label: strings.PropBodyFontFamilyLabel,
                  options: fontFamilyOptions,
                  selectedKey: this.properties.bodyFontFamily || ''
                }),
                PropertyPaneDropdown('bodyFontSize', {
                  label: strings.PropBodyFontSizeLabel,
                  options: [
                    { key: '12px', text: '12px' },
                    { key: '14px', text: '14px' },
                    { key: '16px', text: '16px' },
                    { key: '18px', text: '18px' },
                    { key: '20px', text: '20px' }
                  ],
                  selectedKey: this.properties.bodyFontSize || '14px'
                }),
                PropertyPaneDropdown('bodyFontStyle', {
                  label: strings.PropBodyFontStyleLabel,
                  options: fontStyleOptions,
                  selectedKey: this.properties.bodyFontStyle || 'normal'
                }),
                PropertyPaneDropdown('bodyTextAlign', {
                  label: strings.PropBodyTextAlignLabel,
                  options: this.getTextAlignOptions(),
                  selectedKey: this.properties.bodyTextAlign || 'left'
                }),
                PropertyPaneCheckbox('bodyFontBold', {
                  text: strings.PropBodyBoldLabel,
                  checked: this.properties.bodyFontBold === true
                })
              ]
            },
            {
              groupName: strings.PropertyGroupDateDisplay,
              groupFields: [
                PropertyPaneDropdown('dateDisplayFormat', {
                  label: strings.PropDateDisplayFormatLabel,
                  options: [
                    { key: 'mdy', text: 'MM/DD/YYYY' },
                    { key: 'dmy', text: 'DD/MM/YYYY' },
                    { key: 'ymd', text: 'YYYY-MM-DD' },
                    { key: 'custom', text: strings.PropDateDisplayFormatCustom }
                  ],
                  selectedKey: this.properties.dateDisplayFormat || 'mdy'
                }),
                ...(this.properties.dateDisplayFormat === 'custom' ? [
                  PropertyPaneTextField('dateCustomFormat', {
                    label: strings.PropDateCustomFormatLabel,
                    description: strings.PropDateCustomFormatDescription,
                    placeholder: 'MM/DD/YYYY',
                    value: this.properties.dateCustomFormat || ''
                  }),
                  PropertyPaneDropdown('dateCustomFormatCase', {
                    label: strings.PropCustomFormatTextCaseLabel,
                    options: [
                      { key: 'default', text: strings.PropCustomFormatTextCaseDefault },
                      { key: 'upper', text: strings.PropCustomFormatTextCaseUpper },
                      { key: 'lower', text: strings.PropCustomFormatTextCaseLower }
                    ],
                    selectedKey: this.properties.dateCustomFormatCase || 'default'
                  })
                ] : []),
                PropertyPaneDropdown('timeDisplayFormat', {
                  label: strings.PropTimeDisplayFormatLabel,
                  options: [
                    { key: '24hour', text: '24-hour (HH:mm)' },
                    { key: '12hour', text: '12-hour (hh:mm AM/PM)' },
                    { key: 'custom', text: strings.PropTimeDisplayFormatCustom }
                  ],
                  selectedKey: this.properties.timeDisplayFormat || '24hour'
                }),
                ...(this.properties.timeDisplayFormat === 'custom' ? [
                  PropertyPaneTextField('timeCustomFormat', {
                    label: strings.PropTimeCustomFormatLabel,
                    description: strings.PropTimeCustomFormatDescription,
                    placeholder: 'MM/DD/YYYY HH:mm',
                    value: this.properties.timeCustomFormat || ''
                  }),
                  PropertyPaneDropdown('timeCustomFormatCase', {
                    label: strings.PropCustomFormatTextCaseLabel,
                    options: [
                      { key: 'default', text: strings.PropCustomFormatTextCaseDefault },
                      { key: 'upper', text: strings.PropCustomFormatTextCaseUpper },
                      { key: 'lower', text: strings.PropCustomFormatTextCaseLower }
                    ],
                    selectedKey: this.properties.timeCustomFormatCase || 'default'
                  })
                ] : []),
                PropertyPaneDropdown('timeMinuteIncrement', {
                  label: strings.PropTimeMinuteIncrementLabel,
                  options: [
                    { key: 1, text: 'Every 1 minute' },
                    { key: 5, text: 'Every 5 minutes' },
                    { key: 10, text: 'Every 10 minutes' },
                    { key: 15, text: 'Every 15 minutes' }
                  ],
                  selectedKey: [1, 5, 10, 15].indexOf(parseInt(String(this.properties.timeMinuteIncrement || '5'), 10)) >= 0
                    ? parseInt(String(this.properties.timeMinuteIncrement || '5'), 10) : 5
                })
              ]
            },
            {
              groupName: strings.PropertyGroupSelectedStyle,
              groupFields: [
                PropertyFieldColorPicker('selectedTextColor', {
                  label: strings.PropSelectedTextColorLabel,
                  selectedColor: this.properties.selectedTextColor || '',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'selectedTextColorField'
                }),
                PropertyFieldColorPicker('selectedBackgroundColor', {
                  label: strings.PropSelectedBackgroundColorLabel,
                  selectedColor: this.properties.selectedBackgroundColor || '#eef6ff',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'selectedBackgroundColorField'
                }),
                PropertyPaneDropdown('selectedFontStyle', {
                  label: strings.PropSelectedFontStyleLabel,
                  options: fontStyleOptions,
                  selectedKey: this.properties.selectedFontStyle || 'normal'
                }),
                PropertyPaneCheckbox('selectedFontBold', {
                  text: strings.PropSelectedBoldLabel,
                  checked: this.properties.selectedFontBold === true
                })
              ]
            },
            {
              groupName: strings.PropertyGroupHeaderStyle,
              groupFields: [
                PropertyFieldColorPicker('headerTextColor', {
                  label: strings.PropHeaderTextColorLabel,
                  selectedColor: this.properties.headerTextColor || '',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'headerTextColorField'
                }),
                PropertyFieldColorPicker('headerBackgroundColor', {
                  label: strings.PropHeaderBackgroundColorLabel,
                  selectedColor: this.properties.headerBackgroundColor || '',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'headerBackgroundColorField'
                }),
                PropertyPaneDropdown('headerFontFamily', {
                  label: strings.PropHeaderFontFamilyLabel,
                  options: fontFamilyOptions,
                  selectedKey: this.properties.headerFontFamily || ''
                }),
                PropertyPaneDropdown('headerFontSize', {
                  label: strings.PropHeaderFontSizeLabel,
                  options: [
                    { key: '12px', text: '12px' },
                    { key: '14px', text: '14px' },
                    { key: '16px', text: '16px' },
                    { key: '18px', text: '18px' },
                    { key: '20px', text: '20px' }
                  ],
                  selectedKey: this.properties.headerFontSize || '14px'
                }),
                PropertyPaneDropdown('headerFontStyle', {
                  label: strings.PropHeaderFontStyleLabel,
                  options: fontStyleOptions,
                  selectedKey: this.properties.headerFontStyle || 'normal'
                }),
                PropertyPaneDropdown('headerTextAlign', {
                  label: strings.PropHeaderTextAlignLabel,
                  options: this.getTextAlignOptions(),
                  selectedKey: this.properties.headerTextAlign || 'left'
                }),
                PropertyPaneCheckbox('headerFontBold', {
                  text: strings.PropHeaderBoldLabel,
                  checked: this.properties.headerFontBold === true
                })
              ]
            },
            {
              groupName: strings.PropertyGroupTableStyle,
              groupFields: [
                PropertyFieldColorPicker('tableBackgroundColor', {
                  label: strings.PropTableBackgroundColorLabel,
                  selectedColor: this.properties.tableBackgroundColor || '#ffffff',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'tableBackgroundColorField'
                }),
                PropertyFieldColorPicker('tableBorderColor', {
                  label: strings.PropTableBorderColorLabel,
                  selectedColor: this.properties.tableBorderColor || '#cccccc',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'tableBorderColorField'
                }),
                PropertyPaneDropdown('tableBorderWidth', {
                  label: strings.PropTableBorderWidthLabel,
                  options: [
                    { key: '0px', text: 'None' },
                    { key: '1px', text: '1px' },
                    { key: '2px', text: '2px' },
                    { key: '3px', text: '3px' },
                    { key: '4px', text: '4px' },
                    { key: '5px', text: '5px' }
                  ],
                  selectedKey: this.properties.tableBorderWidth || '1px'
                }),
                PropertyPaneSlider('tableRowLineWidth', {
                  label: strings.PropTableRowLineWidthLabel,
                  min: 0,
                  max: 10,
                  step: 1,
                  value: typeof this.properties.tableRowLineWidth === 'number' ? this.properties.tableRowLineWidth : 1
                }),
                PropertyPaneDropdown('tableCornerStyle', {
                  label: strings.PropTableCornerStyleLabel,
                  options: [
                    { key: 'square', text: strings.PropCornerStyleSquare },
                    { key: 'rounded', text: strings.PropCornerStyleRounded }
                  ],
                  selectedKey: this.properties.tableCornerStyle || 'square'
                }),
                ...((this.properties.tableCornerStyle || 'square') === 'rounded' ? [
                  PropertyPaneSlider('tableCornerRadius', {
                    label: strings.PropTableCornerRadiusLabel,
                    min: 0,
                    max: 40,
                    step: 1,
                    value: typeof this.properties.tableCornerRadius === 'number' ? this.properties.tableCornerRadius : 8
                  })
                ] : []),
                PropertyPaneCheckbox('alternateRowShading', {
                  text: strings.PropAlternateRowShadingLabel,
                  checked: this.properties.alternateRowShading === true
                }),
                PropertyFieldColorPicker('alternateRowShadingColor', {
                  label: strings.PropAlternateRowShadingColorLabel,
                  selectedColor: this.properties.alternateRowShadingColor || '#f9f9f9',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'alternateRowShadingColorField'
                })
              ]
            },
            {              groupName: strings.PropertyGroupWebpartStyle,
              groupFields: [
                PropertyFieldColorPicker('webpartBackgroundColor', {
                  label: strings.PropWebpartBackgroundColorLabel,
                  selectedColor: this.properties.webpartBackgroundColor || '#ffffff',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'webpartBackgroundColorField'
                }),
                PropertyFieldColorPicker('webpartBorderColor', {
                  label: strings.PropWebpartBorderColorLabel,
                  selectedColor: this.properties.webpartBorderColor || '#ccc',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'webpartBorderColorField'
                }),
                PropertyPaneSlider('webpartBorderWidth', {
                  label: strings.PropWebpartBorderWidthLabel,
                  min: 0,
                  max: 20,
                  step: 1,
                  value: this.properties.webpartBorderWidth || 0
                }),
                PropertyPaneDropdown('cornerStyle', {
                  label: strings.PropCornerStyleLabel,
                  options: [
                    { key: 'square', text: strings.PropCornerStyleSquare },
                    { key: 'rounded', text: strings.PropCornerStyleRounded }
                  ],
                  selectedKey: this.properties.cornerStyle || 'square'
                }),
                ...((this.properties.cornerStyle || 'square') === 'rounded' ? [
                  PropertyPaneSlider('cornerRadius', {
                    label: strings.PropCornerRadiusLabel,
                    min: 0,
                    max: 40,
                    step: 1,
                    value: typeof this.properties.cornerRadius === 'number' ? this.properties.cornerRadius : 12
                  })
                ] : [])
              ]
            },
            {              groupName: strings.PropertyGroupButtonStyle,
              groupFields: [
                PropertyFieldColorPicker('buttonTextColor', {
                  label: strings.PropButtonTextColorLabel,
                  selectedColor: this.properties.buttonTextColor || '#000000',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'buttonTextColorField'
                }),
                PropertyFieldColorPicker('buttonBackgroundColor', {
                  label: strings.PropButtonBackgroundColorLabel,
                  selectedColor: this.properties.buttonBackgroundColor || '#f0f0f0',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'buttonBackgroundColorField'
                }),
                PropertyPaneDropdown('buttonFontFamily', {
                  label: strings.PropButtonFontFamilyLabel,
                  options: fontFamilyOptions,
                  selectedKey: this.properties.buttonFontFamily || ''
                }),
                PropertyPaneDropdown('buttonFontSize', {
                  label: strings.PropButtonFontSizeLabel,
                  options: [
                    { key: '12px', text: '12px' },
                    { key: '14px', text: '14px' },
                    { key: '16px', text: '16px' },
                    { key: '18px', text: '18px' },
                    { key: '20px', text: '20px' }
                  ],
                  selectedKey: this.properties.buttonFontSize || '14px'
                }),
                PropertyPaneDropdown('buttonFontStyle', {
                  label: strings.PropButtonFontStyleLabel,
                  options: fontStyleOptions,
                  selectedKey: this.properties.buttonFontStyle || 'normal'
                }),
                PropertyPaneCheckbox('buttonFontBold', {
                  text: strings.PropButtonBoldLabel,
                  checked: this.properties.buttonFontBold === true
                }),
                PropertyPaneDropdown('buttonCornerStyle', {
                  label: strings.PropButtonCornerStyleLabel,
                  options: [
                    { key: 'square', text: strings.PropCornerStyleSquare },
                    { key: 'rounded', text: strings.PropCornerStyleRounded }
                  ],
                  selectedKey: this.properties.buttonCornerStyle || 'square'
                }),
                ...((this.properties.buttonCornerStyle || 'square') === 'rounded' ? [
                  PropertyPaneSlider('buttonCornerRadius', {
                    label: strings.PropButtonCornerRadiusLabel,
                    min: 0,
                    max: 40,
                    step: 1,
                    value: typeof this.properties.buttonCornerRadius === 'number' ? this.properties.buttonCornerRadius : 4
                  })
                ] : [])
              ]
            },
            {
              groupName: 'Diagnostics',
              groupFields: [
                PropertyPaneOverrideCss('overrideCssUrl', this.properties.overrideCssUrl || '', this.context, (newValue: string): void => {
                  var oldValue = this.properties.overrideCssUrl || '';
                  this.properties.overrideCssUrl = newValue;
                  this.onPropertyPaneFieldChanged('overrideCssUrl', oldValue, newValue);
                  this.render();
                }),
                PropertyPaneCheckbox('excludeFromTabs', {
                  text: 'Exclude this web part from SPS Tabs',
                  checked: this.properties.excludeFromTabs === true
                }),
                PropertyPaneCheckbox('enableDiagnostics', {
                  text: strings.PropEnableDiagnosticsLabel,
                  checked: this.properties.enableDiagnostics !== false
                })
              ]
            },
            {
              groupName: '',
              groupFields: [
                PropertyPaneLabel('propertyPaneBottomSpacer', {
                  text: ' '
                })
              ]
            }
          ]
        },
        {
          header: {
            description: ''
          },
          groups: [
            {
              groupName: '',
              groupFields: [
                this.createPropertyPanePageTitle('presetFilterPageTitle', strings.PresetFilterPageTitle)
              ]
            },
            {
              groupName: strings.PresetFilterDesignerGroupName,
              groupFields: [
                PropertyPaneDropdown('filterDesignerField', {
                  label: strings.PropFilterDesignerFieldLabel,
                  options: filterFieldOptions,
                  selectedKey: this.properties.filterDesignerField || ''
                }),
                PropertyPaneDropdown('filterDesignerOperator', {
                  label: strings.PropFilterDesignerOperatorLabel,
                  options: [
                    { key: 'eq', text: strings.RuntimeFilterOperatorEquals },
                    { key: 'ne', text: strings.RuntimeFilterOperatorNotEquals },
                    { key: 'contains', text: strings.RuntimeFilterOperatorContains },
                    { key: 'notcontains', text: strings.RuntimeFilterOperatorNotContains },
                    { key: 'startswith', text: strings.RuntimeFilterOperatorStartsWith },
                    { key: 'endswith', text: strings.RuntimeFilterOperatorEndsWith },
                    { key: 'gt', text: strings.RuntimeFilterOperatorGreaterThan },
                    { key: 'ge', text: strings.RuntimeFilterOperatorGreaterThanOrEqual },
                    { key: 'lt', text: strings.RuntimeFilterOperatorLessThan },
                    { key: 'le', text: strings.RuntimeFilterOperatorLessThanOrEqual }
                  ],
                  selectedKey: this.properties.filterDesignerOperator || 'contains'
                }),
                PropertyPaneDropdown('filterDesignerLogical', {
                  label: strings.PropFilterDesignerLogicalLabel,
                  options: [
                    { key: 'and', text: strings.PropFilterDesignerLogicalAnd },
                    { key: 'or', text: strings.PropFilterDesignerLogicalOr }
                  ],
                  selectedKey: this.properties.filterDesignerLogical || 'and'
                }),
                PropertyPaneDropdown('filterDesignerValueType', {
                  label: strings.PropFilterDesignerValueTypeLabel,
                  options: [
                    { key: 'static', text: strings.PropFilterDesignerValueTypeStatic },
                    { key: 'expression', text: strings.PropFilterDesignerValueTypeExpression },
                    ...(this.supportsFilterFieldValue(this.properties.filterDesignerField || '') ? [{ key: 'fieldValue', text: 'Field value' }] : [])
                  ],
                  selectedKey: this.properties.filterDesignerValueType || 'static'
                }),
                ...(this.properties.filterDesignerValueType !== 'expression' && this.properties.filterDesignerValueType !== 'fieldValue'
                  && this.supportsRuleValuePicker(this.properties.filterDesignerField) ? [
                  this.createRuleValuePicker(this.properties.filterDesignerField, 'filterDesignerValue')
                ] : []),
                ...(this.properties.filterDesignerValueType !== 'fieldValue' ? [PropertyPaneTextField('filterDesignerValue', {
                  label: this.properties.filterDesignerValueType === 'expression' ? strings.PropFilterDesignerExpressionLabel : strings.PropFilterDesignerValueLabel,
                  placeholder: this.properties.filterDesignerValueType === 'expression' ? strings.PropFilterDesignerExpressionPlaceholder : strings.PropFilterDesignerValuePlaceholder,
                  value: this.properties.filterDesignerValue || ''
                })] : []),
                ...(this.properties.filterDesignerValueType === 'expression' ? [
                  this.createFilterExpressionHelpField()
                ] : []),
                ...(this.properties.filterDesignerValueType === 'fieldValue' && !this.isMultiFilterField(this.properties.filterDesignerField || '') && (this._fieldChoicesByInternalName[this.properties.filterDesignerField || ''] || []).length > 0 ? [
                  PropertyPaneDropdown('filterDesignerValue', {
                    label: 'Select field value',
                    options: (this._fieldChoicesByInternalName[this.properties.filterDesignerField || ''] || []).map(function(choice: string) { return { key: choice, text: choice }; }),
                    selectedKey: this.properties.filterDesignerValue || ''
                  })
                ] : []),
                ...(this.properties.filterDesignerValueType === 'fieldValue' && this.isMultiFilterField(this.properties.filterDesignerField || '') ? [
                  this.createFilterMultiValuePicker(this.isLookupTypeField(this.properties.filterDesignerField || '') ? this._filterLookupItemOptions : (this._fieldChoicesByInternalName[this.properties.filterDesignerField || ''] || []).map(function(choice: string) { return { key: choice, text: choice }; }))
                ] : []),
                ...(this.properties.filterDesignerValueType !== 'expression' && this.isLookupTypeField(this.properties.filterDesignerField || '') ? [
                  PropertyPaneLabel('filterLookupHelperTitle', {
                    text: strings.PropFilterDesignerReferenceHelp
                  }),
                  PropertyPaneButton('loadFilterLookupItems', {
                    text: strings.PropFilterDesignerRefreshValuesLabel,
                    buttonType: PropertyPaneButtonType.Normal,
                    onClick: this.handleLoadFilterLookupItems.bind(this)
                  }),
                  ...(this.properties.filterDesignerValueType !== 'fieldValue' || !this.isMultiFilterField(this.properties.filterDesignerField) ? [
                  PropertyPaneDropdown('filterDesignerLookupPick', {
                    label: strings.PropFilterDesignerReferenceValueLabel,
                    options: this._filterLookupItemOptions.length > 0 ? this._filterLookupItemOptions : [{ key: '', text: 'No items loaded yet' }],
                    selectedKey: this.properties.filterDesignerLookupPick || ''
                  }),
                  PropertyPaneButton('applyFilterLookupPick', {
                    text: 'Use selected value',
                    buttonType: PropertyPaneButtonType.Normal,
                    onClick: this.handleApplyFilterLookupPick.bind(this)
                  })
                  ] : []),
                  PropertyPaneLabel('filterLookupHelperResult', {
                    text: this._filterLookupMessage || strings.PropFilterDesignerReferenceHelp
                  }),
                ] : []),
                PropertyPaneButton('addFilterDesignerCondition', {
                  text: strings.PropFilterDesignerAddButtonLabel,
                  buttonType: PropertyPaneButtonType.Primary,
                  onClick: this.handleAddFilterDesignerCondition.bind(this)
                }),
                PropertyPaneDropdown('filterDesignerSelectedIndex', {
                  label: strings.PropFilterDesignerExistingLabel,
                  options: filterConditionOptions,
                  selectedKey: this.properties.filterDesignerSelectedIndex || ''
                }),
                PropertyPaneButton('loadFilterDesignerCondition', {
                  text: strings.PropFilterDesignerLoadButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleLoadSelectedFilterCondition.bind(this)
                }),
                PropertyPaneButton('updateFilterDesignerCondition', {
                  text: strings.PropFilterDesignerUpdateButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleUpdateSelectedFilterCondition.bind(this)
                }),
                PropertyPaneButton('removeFilterDesignerCondition', {
                  text: strings.PropFilterDesignerRemoveButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleRemoveSelectedFilterCondition.bind(this)
                }),
                PropertyPaneButton('resetFilterDesignerJson', {
                  text: strings.PropFilterDesignerResetButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleResetFilterJson.bind(this)
                }),
                PropertyPaneLabel('filterDesignerResult', {
                  text: this._filterDesignerMessage || strings.PropFilterDesignerStatusPlaceholder
                })
              ]
            },
            {
              groupName: strings.PresetFilterJsonGroupName,
              groupFields: [
                PropertyPaneTextField('filterJson', {
                  label: strings.PropFilterJsonLabel,
                  placeholder: strings.PropFilterJsonPlaceholder,
                  value: this.properties.filterJson || '',
                  multiline: true,
                  resizable: true,
                  rows: 10,
                  description: strings.PropFilterJsonHelp
                }),
                PropertyPaneButton('validateFilterJson', {
                  text: strings.PropValidateFilterJsonButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleValidateFilterJson.bind(this)
                }),
                PropertyPaneLabel('validateFilterJsonResult', {
                  text: this._filterJsonValidationMessage || strings.JsonValidationResultPlaceholder
                })
              ]
            }
          ]
        },
        {
          header: {
            description: ''
          },
          groups: [
            {
              groupName: '',
              groupFields: [
                this.createPropertyPanePageTitle('conditionalStylePageTitle', strings.ConditionalStylePageTitle)
              ]
            },
            {
              groupName: strings.ConditionalStyleSummaryGroupName,
              groupFields: [
                PropertyPaneLabel('conditionalStyleRuleSummaryLabel', {
                  text: conditionalStyleRuleSummaryText
                })
              ]
            },
            {
              groupName: strings.ConditionalStyleDesignerGroupName,
              groupFields: [
                PropertyPaneTextField('conditionalStyleRuleName', {
                  label: strings.PropConditionalStyleRuleNameLabel,
                  placeholder: strings.PropConditionalStyleRuleNamePlaceholder,
                  value: this.properties.conditionalStyleRuleName || ''
                }),
                PropertyPaneDropdown('conditionalStyleScope', {
                  label: strings.PropConditionalStyleScopeLabel,
                  options: [
                    { key: 'row', text: strings.PropConditionalStyleScopeRow },
                    { key: 'column', text: strings.PropConditionalStyleScopeColumn }
                  ],
                  selectedKey: this.properties.conditionalStyleScope || 'row'
                }),
                ...(this.properties.conditionalStyleScope === 'column' ? [
                  PropertyPaneDropdown('conditionalStyleApplyField', {
                    label: strings.PropConditionalStyleApplyFieldLabel,
                    options: conditionalStyleFieldOptions,
                    selectedKey: this.properties.conditionalStyleApplyField || ''
                  })
                ] : []),
                PropertyPaneDropdown('conditionalStyleConditionField', {
                  label: strings.PropConditionalStyleConditionFieldLabel,
                  options: conditionalStyleFieldOptions,
                  selectedKey: this.properties.conditionalStyleConditionField || ''
                }),
                PropertyPaneDropdown('conditionalStyleConditionOperator', {
                  label: strings.PropConditionalStyleConditionOperatorLabel,
                  options: [
                    { key: 'eq', text: strings.RuntimeFilterOperatorEquals },
                    { key: 'ne', text: strings.RuntimeFilterOperatorNotEquals },
                    { key: 'contains', text: strings.RuntimeFilterOperatorContains },
                    { key: 'notcontains', text: strings.RuntimeFilterOperatorNotContains },
                    { key: 'startswith', text: strings.RuntimeFilterOperatorStartsWith },
                    { key: 'endswith', text: strings.RuntimeFilterOperatorEndsWith },
                    { key: 'gt', text: strings.RuntimeFilterOperatorGreaterThan },
                    { key: 'ge', text: strings.RuntimeFilterOperatorGreaterThanOrEqual },
                    { key: 'lt', text: strings.RuntimeFilterOperatorLessThan },
                    { key: 'le', text: strings.RuntimeFilterOperatorLessThanOrEqual }
                  ],
                  selectedKey: this.properties.conditionalStyleConditionOperator || 'eq'
                }),
                PropertyPaneDropdown('conditionalStyleConditionLogical', {
                  label: strings.PropConditionalStyleConditionLogicalLabel,
                  options: [
                    { key: 'and', text: strings.PropFilterDesignerLogicalAnd },
                    { key: 'or', text: strings.PropFilterDesignerLogicalOr }
                  ],
                  selectedKey: this.properties.conditionalStyleConditionLogical || 'and'
                }),
                PropertyPaneCheckbox('conditionalStyleEnabled', {
                  text: strings.PropConditionalStyleEnabledLabel,
                  checked: this.properties.conditionalStyleEnabled !== false
                }),
                PropertyPaneTextField('conditionalStylePriority', {
                  label: strings.PropConditionalStylePriorityLabel,
                  placeholder: strings.PropConditionalStylePriorityPlaceholder,
                  value: this.properties.conditionalStylePriority || '100'
                }),
                PropertyPaneDropdown('conditionalStyleConditionValueType', {
                  label: strings.PropFilterDesignerValueTypeLabel,
                  options: [
                    { key: 'static', text: strings.PropFilterDesignerValueTypeStatic },
                    { key: 'expression', text: strings.PropFilterDesignerValueTypeExpression }
                  ],
                  selectedKey: this.properties.conditionalStyleConditionValueType || 'static'
                }),
                ...(this.properties.conditionalStyleConditionValueType !== 'expression'
                  && this.supportsRuleValuePicker(this.properties.conditionalStyleConditionField) ? [
                  this.createRuleValuePicker(this.properties.conditionalStyleConditionField, 'conditionalStyleConditionValue')
                ] : []),
                PropertyPaneTextField('conditionalStyleConditionValue', {
                  label: this.properties.conditionalStyleConditionValueType === 'expression' ? strings.PropFilterDesignerExpressionLabel : strings.PropConditionalStyleConditionValueLabel,
                  placeholder: this.properties.conditionalStyleConditionValueType === 'expression' ? strings.PropFilterDesignerExpressionPlaceholder : strings.PropConditionalStyleConditionValuePlaceholder,
                  value: this.properties.conditionalStyleConditionValue || ''
                }),
                ...(this.properties.conditionalStyleConditionValueType === 'expression' ? [
                  this.createConditionalStyleExpressionHelpField()
                ] : []),
                ...(this.properties.conditionalStyleConditionValueType !== 'expression' && this.isLookupTypeField(this.properties.conditionalStyleConditionField || '') ? [
                  PropertyPaneLabel('conditionalStyleLookupHelperTitle', {
                    text: strings.PropFilterDesignerReferenceHelp
                  }),
                  PropertyPaneButton('loadConditionalStyleLookupItems', {
                    text: strings.PropFilterDesignerRefreshValuesLabel,
                    buttonType: PropertyPaneButtonType.Normal,
                    onClick: this.handleLoadConditionalStyleLookupItems.bind(this)
                  }),
                  PropertyPaneDropdown('conditionalStyleLookupPick', {
                    label: strings.PropFilterDesignerReferenceValueLabel,
                    options: this._conditionalStyleLookupItemOptions.length > 0 ? this._conditionalStyleLookupItemOptions : [{ key: '', text: 'No items loaded yet' }],
                    selectedKey: this.properties.conditionalStyleLookupPick || ''
                  }),
                  PropertyPaneButton('applyConditionalStyleLookupPick', {
                    text: 'Use selected value',
                    buttonType: PropertyPaneButtonType.Normal,
                    onClick: this.handleApplyConditionalStyleLookupPick.bind(this)
                  }),
                  PropertyPaneLabel('conditionalStyleLookupHelperResult', {
                    text: this._conditionalStyleLookupMessage || strings.PropFilterDesignerReferenceHelp
                  }),
                ] : []),
                PropertyFieldColorPicker('conditionalStyleBackgroundColor', {
                  label: strings.PropConditionalStyleBackgroundColorLabel,
                  selectedColor: this.properties.conditionalStyleBackgroundColor || '',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'conditionalStyleBackgroundColorField-' + String(this._conditionalStyleDesignerRevision)
                }),
                PropertyFieldColorPicker('conditionalStyleForegroundColor', {
                  label: strings.PropConditionalStyleForegroundColorLabel,
                  selectedColor: this.properties.conditionalStyleForegroundColor || '',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'conditionalStyleForegroundColorField-' + String(this._conditionalStyleDesignerRevision)
                }),
                PropertyFieldColorPicker('conditionalStyleBorderColor', {
                  label: strings.PropConditionalStyleBorderColorLabel,
                  selectedColor: this.properties.conditionalStyleBorderColor || '',
                  onPropertyChange: this.handleColorPropertyChange.bind(this),
                  properties: this.properties,
                  style: PropertyFieldColorPickerStyle.Inline,
                  key: 'conditionalStyleBorderColorField-' + String(this._conditionalStyleDesignerRevision)
                }),
                PropertyPaneDropdown('conditionalStyleBorderStyle', {
                  label: strings.PropConditionalStyleBorderStyleLabel,
                  options: [
                    { key: '', text: strings.PropConditionalStyleBorderDefault },
                    { key: 'none', text: strings.PropConditionalStyleBorderNone },
                    { key: 'solid', text: strings.PropConditionalStyleBorderSolid },
                    { key: 'dashed', text: strings.PropConditionalStyleBorderDashed },
                    { key: 'dotted', text: strings.PropConditionalStyleBorderDotted },
                    { key: 'double', text: strings.PropConditionalStyleBorderDouble }
                  ],
                  selectedKey: this.properties.conditionalStyleBorderStyle || ''
                }),
                PropertyPaneSlider('conditionalStyleBorderWidth', {
                  label: strings.PropConditionalStyleBorderWidthLabel,
                  min: 0,
                  max: 20,
                  step: 1,
                  value: typeof this.properties.conditionalStyleBorderWidth === 'number' ? this.properties.conditionalStyleBorderWidth : 0,
                  showValue: true
                }),
                PropertyPaneDropdown('conditionalStyleCornerStyle', {
                  label: strings.PropConditionalStyleCornerStyleLabel,
                  options: [
                    { key: 'square', text: strings.PropConditionalStyleCornerSquare },
                    { key: 'rounded', text: strings.PropConditionalStyleCornerRounded }
                  ],
                  selectedKey: this.properties.conditionalStyleCornerStyle || 'square'
                }),
                ...(this.properties.conditionalStyleCornerStyle === 'rounded' ? [
                  PropertyPaneSlider('conditionalStyleBorderRadius', {
                    label: strings.PropConditionalStyleBorderRadiusLabel,
                    min: 0,
                    max: 40,
                    step: 1,
                    value: typeof this.properties.conditionalStyleBorderRadius === 'number' ? this.properties.conditionalStyleBorderRadius : 8,
                    showValue: true
                  })
                ] : []),
                PropertyPaneDropdown('conditionalStyleFontFamily', {
                  label: strings.PropConditionalStyleFontFamilyLabel,
                  options: fontFamilyOptions,
                  selectedKey: this.properties.conditionalStyleFontFamily || ''
                }),
                PropertyPaneDropdown('conditionalStyleFontSize', {
                  label: strings.PropConditionalStyleFontSizeLabel,
                  options: [
                    { key: '', text: 'Default' },
                    { key: '12px', text: '12px' },
                    { key: '14px', text: '14px' },
                    { key: '16px', text: '16px' },
                    { key: '18px', text: '18px' },
                    { key: '20px', text: '20px' }
                  ],
                  selectedKey: this.properties.conditionalStyleFontSize || ''
                }),
                PropertyPaneDropdown('conditionalStyleFontStyle', {
                  label: strings.PropConditionalStyleFontStyleLabel,
                  options: [
                    { key: '', text: 'Default' },
                    { key: 'normal', text: strings.PropFontStyleNormal },
                    { key: 'italic', text: strings.PropFontStyleItalic },
                    { key: 'oblique', text: strings.PropFontStyleOblique }
                  ],
                  selectedKey: this.properties.conditionalStyleFontStyle || ''
                }),
                PropertyPaneDropdown('conditionalStyleFontWeight', {
                  label: strings.PropConditionalStyleFontWeightLabel,
                  options: [
                    { key: '', text: 'Default' },
                    { key: 'normal', text: 'Normal' },
                    { key: 'bold', text: 'Bold' }
                  ],
                  selectedKey: this.properties.conditionalStyleFontWeight || ''
                }),
                PropertyPaneDropdown('conditionalStyleTextAlign', {
                  label: strings.PropConditionalStyleTextAlignLabel,
                  options: [
                    { key: '', text: 'Default' },
                    { key: 'left', text: strings.PropTextAlignLeft },
                    { key: 'center', text: strings.PropTextAlignCenter },
                    { key: 'right', text: strings.PropTextAlignRight }
                  ],
                  selectedKey: this.properties.conditionalStyleTextAlign || ''
                }),
                PropertyPaneButton('addConditionalStyleCondition', {
                  text: strings.PropConditionalStyleAddButtonLabel,
                  buttonType: PropertyPaneButtonType.Primary,
                  disabled: this._isEditingConditionalStyle,
                  onClick: this.handleAddConditionalStyleCondition.bind(this)
                }),
                ...(this._isEditingConditionalStyle ? [
                  PropertyPaneButton('newConditionalStyle', {
                    text: strings.PropConditionalStyleNewButtonLabel,
                    buttonType: PropertyPaneButtonType.Normal,
                    onClick: this.handleNewConditionalStyle.bind(this)
                  })
                ] : []),
                PropertyPaneDropdown('conditionalStyleSelectedIndex', {
                  label: strings.PropConditionalStyleExistingLabel,
                  options: conditionalStyleConditionOptions,
                  selectedKey: this.properties.conditionalStyleSelectedIndex || ''
                }),
                PropertyPaneButton('loadConditionalStyleCondition', {
                  text: strings.PropConditionalStyleLoadButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleLoadSelectedConditionalStyleCondition.bind(this)
                }),
                PropertyPaneButton('updateConditionalStyleCondition', {
                  text: strings.PropConditionalStyleUpdateButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  disabled: !this._isEditingConditionalStyle,
                  onClick: this.handleUpdateSelectedConditionalStyleCondition.bind(this)
                }),
                PropertyPaneButton('removeConditionalStyleCondition', {
                  text: strings.PropConditionalStyleRemoveButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleRemoveSelectedConditionalStyleCondition.bind(this)
                }),
                PropertyPaneButton('moveConditionalStyleConditionUp', {
                  text: strings.PropConditionalStyleMoveUpButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleMoveConditionalStyleConditionUp.bind(this)
                }),
                PropertyPaneButton('moveConditionalStyleConditionDown', {
                  text: strings.PropConditionalStyleMoveDownButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleMoveConditionalStyleConditionDown.bind(this)
                }),
                PropertyPaneButton('resetConditionalStyleJson', {
                  text: strings.PropConditionalStyleResetButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  disabled: this._isEditingConditionalStyle,
                  onClick: this.handleResetConditionalStyleJson.bind(this)
                }),
                PropertyPaneLabel('conditionalStyleDesignerResult', {
                  text: this._conditionalStyleDesignerMessage || strings.PropConditionalStyleStatusPlaceholder
                })
              ]
            },
            {
              groupName: strings.ConditionalStyleJsonGroupName,
              groupFields: [
                PropertyPaneTextField('conditionalStyleJson', {
                  label: strings.PropConditionalStyleJsonLabel,
                  placeholder: strings.PropConditionalStyleJsonPlaceholder,
                  value: this.properties.conditionalStyleJson || '',
                  multiline: true,
                  resizable: true,
                  rows: 12,
                  description: strings.PropConditionalStyleJsonHelp
                }),
                PropertyPaneButton('validateConditionalStyleJson', {
                  text: strings.PropValidateConditionalStyleJsonButtonLabel,
                  buttonType: PropertyPaneButtonType.Normal,
                  onClick: this.handleValidateConditionalStyleJson.bind(this)
                }),
                PropertyPaneLabel('validateConditionalStyleJsonResult', {
                  text: this._conditionalStyleJsonValidationMessage || strings.ConditionalStyleJsonValidationResultPlaceholder
                })
              ]
            }
          ]
        }
      ]
    };
    this.applyThemePropertyPaneState(configuration);
    return configuration;
  }

  private getAppearanceMode(): string {
    return this.properties.appearanceMode === 'siteTheme' || this.properties.appearanceMode === 'siteThemeOverrides'
      ? this.properties.appearanceMode : 'manual';
  }

  private getThemeColor(semanticName: string, paletteName: string): string {
    var semanticColors = this._currentTheme && this._currentTheme.semanticColors;
    var palette = this._currentTheme && this._currentTheme.palette;
    return String((semanticColors && semanticColors[semanticName]) || (palette && palette[paletteName]) || '');
  }

  private getThemeFontFamily(): string {
    var fonts = this._currentTheme && this._currentTheme.fonts;
    return String((fonts && fonts.medium && fonts.medium.fontFamily) || '');
  }

  private resolveAppearanceValue(manualValue: any, themeValue: string, fallback: string, inheritIsEmpty?: boolean): string {
    var manual = String(manualValue || '').trim();
    if (inheritIsEmpty === true && manual.toLowerCase() === 'inherit') {
      manual = '';
    }
    var mode = this.getAppearanceMode();
    if (mode === 'siteTheme') {
      return themeValue || fallback;
    }
    if (mode === 'siteThemeOverrides') {
      return manual || themeValue || fallback;
    }
    return String(manualValue || '').trim() || fallback;
  }

  private applyThemePropertyPaneState(configuration: IPropertyPaneConfiguration): void {
    if (this.getAppearanceMode() !== 'siteTheme') {
      return;
    }
    var controlledProperties = [
      'bodyTextColor', 'bodyFontFamily', 'selectedTextColor', 'selectedBackgroundColor',
      'headerTextColor', 'headerBackgroundColor', 'headerFontFamily', 'tableBackgroundColor',
      'tableBorderColor', 'alternateRowShadingColor', 'buttonTextColor', 'buttonBackgroundColor',
      'buttonFontFamily', 'webpartBackgroundColor', 'webpartBorderColor'
    ];
    configuration.pages.forEach(function(page: any, pageIndex: number) {
      (page.groups || []).forEach(function(group: any, groupIndex: number) {
        var affected = false;
        group.groupFields = (group.groupFields || []).filter(function(field: any) {
          var propertyName = String(field && field.targetProperty || '');
          if (controlledProperties.indexOf(propertyName) < 0) {
            return true;
          }
          affected = true;
          if (/FontFamily$/.test(propertyName) && field.properties) {
            field.properties.disabled = true;
            return true;
          }
          return false;
        });
        if (affected) {
          group.groupFields.unshift(PropertyPaneLabel('siteThemeNotice' + String(pageIndex) + String(groupIndex), {
            text: 'These colors and fonts are controlled by the site theme.'
          }));
        }
      });
    });
  }

  private getWebPartVersion(): string {
    var solutionVersion = packageSolutionConfig && packageSolutionConfig.solution
      ? String(packageSolutionConfig.solution.version || '')
      : '';
    if (solutionVersion) {
      return solutionVersion;
    }

    var manifestVersion = this.context && this.context.manifest ? String(this.context.manifest.version || '') : '';
    if (manifestVersion && manifestVersion !== '*') {
      return manifestVersion;
    }

    return 'Unknown';
  }

  private openGridDesigner(): void {
    if (!this.properties.listName) {
      return;
    }
    this._isGridDesignerOpen = true;
    this.render();
  }

  private closeGridDesigner(): void {
    this._isGridDesignerOpen = false;
    this.render();
  }

  private saveGridDesign(schemaJson: string): void {
    this.properties.gridSchemaJson = schemaJson;
    this.properties.viewColumns = [];
    this._isGridDesignerOpen = false;
    this.context.propertyPane.refresh();
    this.render();
  }

  private getGridDesignerStatus(): string {
    var json = String(this.properties.gridSchemaJson || '').trim();
    if (!json) {
      return strings.PropGridDesignerNotConfigured;
    }
    try {
      var schema = JSON.parse(json);
      var steps = schema && Array.isArray(schema.steps) ? schema.steps : [];
      var count = 0;
      for (var i = 0; i < steps.length; i += 1) {
        count += steps[i] && Array.isArray(steps[i].fields) ? steps[i].fields.length : 0;
      }
      return strings.PropGridDesignerConfigured.replace('{0}', String(count));
    } catch (_error) {
      return strings.PropGridDesignerInvalid;
    }
  }

  private getFontFamilyOptions(): IDropdownOption[] {
    return [
      { key: '', text: 'Default' },
      { key: 'Segoe UI', text: 'Segoe UI' },
      { key: 'Calibri', text: 'Calibri' },
      { key: 'Arial', text: 'Arial' },
      { key: 'Tahoma', text: 'Tahoma' },
      { key: 'Verdana', text: 'Verdana' },
      { key: 'Georgia', text: 'Georgia' },
      { key: '"Times New Roman"', text: 'Times New Roman' },
      { key: '"Courier New"', text: 'Courier New' }
    ];
  }

  private getFontStyleOptions(): IDropdownOption[] {
    return [
      { key: 'normal', text: strings.PropFontStyleNormal },
      { key: 'italic', text: strings.PropFontStyleItalic },
      { key: 'oblique', text: strings.PropFontStyleOblique },
      { key: 'initial', text: strings.PropFontStyleInitial },
      { key: 'inherit', text: strings.PropFontStyleInherit },
      { key: 'unset', text: strings.PropFontStyleUnset }
    ];
  }

  private getTextAlignOptions(): IDropdownOption[] {
    return [
      { key: 'left', text: strings.PropTextAlignLeft },
      { key: 'center', text: strings.PropTextAlignCenter },
      { key: 'right', text: strings.PropTextAlignRight }
    ];
  }

  private validateJsonText(raw: string | undefined, expectedShape: 'array' | 'object'): { valid: boolean; message: string } {
    var source = String(raw || '').trim();
    if (!source) {
      return {
        valid: true,
        message: strings.JsonValidationEmpty
      };
    }

    try {
      var parsed = JSON.parse(source);
      if (expectedShape === 'array' && !Array.isArray(parsed)) {
        return {
          valid: false,
          message: strings.JsonValidationExpectedArray
        };
      }

      if (expectedShape === 'object' && (!parsed || typeof parsed !== 'object' || Array.isArray(parsed))) {
        return {
          valid: false,
          message: strings.JsonValidationExpectedObject
        };
      }

      return {
        valid: true,
        message: strings.JsonValidationSuccess
      };
    } catch (error) {
      return {
        valid: false,
        message: strings.JsonValidationFailedPrefix + ': ' + (error && error.message ? error.message : '')
      };
    }
  }

  private parseFilterJsonArray(raw: string | undefined): any[] {
    var source = String(raw || '').trim();
    if (!source) {
      return [];
    }

    var parsed = JSON.parse(source);
    if (!Array.isArray(parsed)) {
      throw new Error(strings.JsonValidationExpectedArray);
    }

    return parsed;
  }

  private handleValidateFilterJson(): void {
    var result = this.validateJsonText(this.properties.filterJson, 'array');
    this._filterJsonValidationMessage = result.message;
    this.context.propertyPane.refresh();
  }

  private handleAddFilterDesignerCondition(): void {
    try {
      var field = String(this.properties.filterDesignerField || '').trim();
      if (!field) {
        this._filterDesignerMessage = strings.PropFilterDesignerFieldRequired;
        this.context.propertyPane.refresh();
        return;
      }

      var operator = String(this.properties.filterDesignerOperator || 'contains').trim().toLowerCase();
      var logical = String(this.properties.filterDesignerLogical || 'and').trim().toLowerCase();
      var valueType = this.properties.filterDesignerValueType === 'expression' ? 'expression' : (this.properties.filterDesignerValueType === 'fieldValue' ? 'fieldValue' : 'static');
      var value = String(this.properties.filterDesignerValue || '').trim();
      if (!value) {
        this._filterDesignerMessage = strings.PropFilterDesignerValueRequired;
        this.context.propertyPane.refresh();
        return;
      }
      if (valueType === 'expression' && !this.isSupportedFilterExpression(value)) {
        this._filterDesignerMessage = strings.PropFilterDesignerExpressionInvalid;
        this.context.propertyPane.refresh();
        return;
      }
      var persistedValue: any = valueType === 'fieldValue' && this.isMultiFilterField(field) ? this.getSelectedFilterFieldValues() : value;

      var existing = this.parseFilterJsonArray(this.properties.filterJson);
      existing.push({
        field: field,
        operator: operator,
        logical: logical,
        valueType: valueType,
        value: persistedValue
      });

      this.properties.filterJson = JSON.stringify(existing, null, 2);
      this._filterDesignerMessage = strings.PropFilterDesignerAddSuccess;
      this._filterJsonValidationMessage = strings.JsonValidationSuccess;
    } catch (error) {
      this._filterDesignerMessage = error && error.message ? error.message : strings.PropFilterDesignerActionFailed;
    }

    this.context.propertyPane.refresh();
    this.render();
  }

  private handleLoadSelectedFilterCondition(): void {
    try {
      var index = parseInt(String(this.properties.filterDesignerSelectedIndex || ''), 10);
      var existing = this.parseFilterJsonArray(this.properties.filterJson);
      if (isNaN(index) || index < 0 || index >= existing.length) {
        this._filterDesignerMessage = strings.PropFilterDesignerSelectValid;
        this.context.propertyPane.refresh();
        return;
      }

      var selected = existing[index] || {};
      this.properties.filterDesignerField = String(selected.field || '');
      this.properties.filterDesignerOperator = (String(selected.operator || 'contains').toLowerCase() as any);
      this.properties.filterDesignerLogical = (String(selected.logical || 'and').toLowerCase() as any);
      var storedValueType = String(selected.valueType || '').toLowerCase();
      this.properties.filterDesignerValueType = storedValueType === 'expression' ? 'expression' : (storedValueType === 'fieldvalue' ? 'fieldValue' : 'static');
      this.properties.filterDesignerValue = Array.isArray(selected.value) ? JSON.stringify(selected.value) : String(selected.value === undefined || selected.value === null ? '' : selected.value);
      this._filterDesignerMessage = strings.PropFilterDesignerLoadSuccess;
      if (this.properties.filterDesignerValueType !== 'expression' && this.isLookupTypeField(this.properties.filterDesignerField)) {
        this.handleLoadFilterLookupItems();
      }
    } catch (error) {
      this._filterDesignerMessage = error && error.message ? error.message : strings.PropFilterDesignerActionFailed;
    }

    this.context.propertyPane.refresh();
  }

  private handleUpdateSelectedFilterCondition(): void {
    try {
      var index = parseInt(String(this.properties.filterDesignerSelectedIndex || ''), 10);
      var existing = this.parseFilterJsonArray(this.properties.filterJson);
      if (isNaN(index) || index < 0 || index >= existing.length) {
        this._filterDesignerMessage = strings.PropFilterDesignerSelectValid;
        this.context.propertyPane.refresh();
        return;
      }

      var field = String(this.properties.filterDesignerField || '').trim();
      if (!field) {
        this._filterDesignerMessage = strings.PropFilterDesignerFieldRequired;
        this.context.propertyPane.refresh();
        return;
      }

      var value = String(this.properties.filterDesignerValue || '').trim();
      if (!value) {
        this._filterDesignerMessage = strings.PropFilterDesignerValueRequired;
        this.context.propertyPane.refresh();
        return;
      }
      var valueType = this.properties.filterDesignerValueType === 'expression' ? 'expression' : (this.properties.filterDesignerValueType === 'fieldValue' ? 'fieldValue' : 'static');
      if (valueType === 'expression' && !this.isSupportedFilterExpression(value)) {
        this._filterDesignerMessage = strings.PropFilterDesignerExpressionInvalid;
        this.context.propertyPane.refresh();
        return;
      }
      var persistedValue: any = valueType === 'fieldValue' && this.isMultiFilterField(field) ? this.getSelectedFilterFieldValues() : value;

      existing[index] = {
        field: field,
        operator: String(this.properties.filterDesignerOperator || 'contains').trim().toLowerCase(),
        logical: String(this.properties.filterDesignerLogical || 'and').trim().toLowerCase(),
        valueType: valueType,
        value: persistedValue
      };

      this.properties.filterJson = JSON.stringify(existing, null, 2);
      this._filterDesignerMessage = strings.PropFilterDesignerUpdateSuccess;
      this._filterJsonValidationMessage = strings.JsonValidationSuccess;
    } catch (error) {
      this._filterDesignerMessage = error && error.message ? error.message : strings.PropFilterDesignerActionFailed;
    }

    this.context.propertyPane.refresh();
    this.render();
  }

  private handleRemoveSelectedFilterCondition(): void {
    try {
      var index = parseInt(String(this.properties.filterDesignerSelectedIndex || ''), 10);
      var existing = this.parseFilterJsonArray(this.properties.filterJson);
      if (isNaN(index) || index < 0 || index >= existing.length) {
        this._filterDesignerMessage = strings.PropFilterDesignerSelectValid;
        this.context.propertyPane.refresh();
        return;
      }

      existing.splice(index, 1);
      this.properties.filterJson = JSON.stringify(existing, null, 2);
      this.properties.filterDesignerSelectedIndex = '';
      this._filterDesignerMessage = strings.PropFilterDesignerRemoveSuccess;
      this._filterJsonValidationMessage = existing.length === 0 ? strings.JsonValidationEmpty : strings.JsonValidationSuccess;
    } catch (error) {
      this._filterDesignerMessage = error && error.message ? error.message : strings.PropFilterDesignerActionFailed;
    }

    this.context.propertyPane.refresh();
    this.render();
  }

  private handleResetFilterJson(): void {
    this.properties.filterJson = '';
    this.properties.filterDesignerSelectedIndex = '';
    this._filterJsonValidationMessage = strings.JsonValidationEmpty;
    this._filterDesignerMessage = strings.PropFilterDesignerResetSuccess;
    this.context.propertyPane.refresh();
    this.render();
  }

  private isSupportedFilterExpression(value: string): boolean {
    var normalized = String(value || '').trim().toLowerCase();
    var hours = /^now\(\s*([+-]?\d+)h\s*\)$/.exec(normalized);
    if (hours) { return isFinite(new Date(new Date().getTime() + Number(hours[1]) * 3600000).getTime()); }
    return normalized === 'today'
      || normalized === 'now'
      || normalized === 'me'
      || normalized === 'me.email'
      || normalized === 'me.login'
      || normalized === 'me.id'
      || /^date\(\s*[+-]?\d+\s*\)$/.test(normalized);
  }

  private parseConditionalStyleJsonArray(raw: string | undefined): any[] {
    var source = String(raw || '').trim();
    if (!source) {
      return [];
    }

    var parsed = JSON.parse(source);
    if (!Array.isArray(parsed)) {
      throw new Error(strings.JsonValidationExpectedArray);
    }

    return parsed;
  }

  private handleValidateConditionalStyleJson(): void {
    var result = this.validateJsonText(this.properties.conditionalStyleJson, 'array');
    this._conditionalStyleJsonValidationMessage = result.message;
    this.context.propertyPane.refresh();
  }

  private parseConditionalStylePriority(raw: string | undefined): number {
    var parsed = parseInt(String(raw || '').trim(), 10);
    if (isNaN(parsed)) {
      return 100;
    }

    return parsed;
  }

  private createConditionalStyleEntryFromDesigner(): any {
    var ruleName = String(this.properties.conditionalStyleRuleName || '').trim();
    if (!ruleName) {
      throw new Error(strings.PropConditionalStyleRuleNameRequired);
    }

    var scope = String(this.properties.conditionalStyleScope || 'row').trim().toLowerCase();
    if (scope !== 'row' && scope !== 'column') {
      scope = 'row';
    }

    var applyField = String(this.properties.conditionalStyleApplyField || '').trim();
    if (scope === 'column' && !applyField) {
      throw new Error(strings.PropConditionalStyleApplyFieldRequired);
    }

    var conditionField = String(this.properties.conditionalStyleConditionField || '').trim();
    if (!conditionField) {
      throw new Error(strings.PropConditionalStyleConditionFieldRequired);
    }

    var conditionValue = String(this.properties.conditionalStyleConditionValue || '').trim();
    if (!conditionValue) {
      throw new Error(strings.PropConditionalStyleConditionValueRequired);
    }
    var conditionValueType = this.properties.conditionalStyleConditionValueType === 'expression' ? 'expression' : 'static';
    if (conditionValueType === 'expression' && !this.isSupportedFilterExpression(conditionValue)) {
      throw new Error(strings.PropFilterDesignerExpressionInvalid);
    }

    return {
      rule: ruleName,
      scope: scope,
      applyField: applyField,
      enabled: this.properties.conditionalStyleEnabled !== false,
      priority: this.parseConditionalStylePriority(this.properties.conditionalStylePriority),
      conditionField: conditionField,
      operator: String(this.properties.conditionalStyleConditionOperator || 'eq').trim().toLowerCase(),
      logical: String(this.properties.conditionalStyleConditionLogical || 'and').trim().toLowerCase(),
      valueType: conditionValueType,
      value: conditionValue,
      style: {
        backgroundColor: String(this.properties.conditionalStyleBackgroundColor || '').trim(),
        color: String(this.properties.conditionalStyleForegroundColor || '').trim(),
        borderColor: String(this.properties.conditionalStyleBorderColor || '').trim(),
        borderStyle: String(this.properties.conditionalStyleBorderStyle || '').trim(),
        borderWidth: this.properties.conditionalStyleBorderStyle
          ? (typeof this.properties.conditionalStyleBorderWidth === 'number' ? this.properties.conditionalStyleBorderWidth : 0) : undefined,
        borderRadius: this.properties.conditionalStyleBorderStyle && this.properties.conditionalStyleCornerStyle === 'rounded'
          ? (typeof this.properties.conditionalStyleBorderRadius === 'number' ? this.properties.conditionalStyleBorderRadius : 8) : 0,
        fontFamily: String(this.properties.conditionalStyleFontFamily || '').trim(),
        fontSize: String(this.properties.conditionalStyleFontSize || '').trim(),
        fontStyle: String(this.properties.conditionalStyleFontStyle || '').trim(),
        fontWeight: String(this.properties.conditionalStyleFontWeight || '').trim(),
        textAlign: String(this.properties.conditionalStyleTextAlign || '').trim()
      }
    };
  }

  private resetConditionalStyleDesigner(): void {
    this.properties.conditionalStyleRuleName = '';
    this.properties.conditionalStyleScope = 'row';
    this.properties.conditionalStyleApplyField = '';
    this.properties.conditionalStyleConditionField = '';
    this.properties.conditionalStyleConditionOperator = 'eq';
    this.properties.conditionalStyleConditionLogical = 'and';
    this.properties.conditionalStyleConditionValueType = 'static';
    this.properties.conditionalStyleEnabled = true;
    this.properties.conditionalStylePriority = '100';
    this.properties.conditionalStyleConditionValue = '';
    this.properties.conditionalStyleBackgroundColor = '';
    this.properties.conditionalStyleForegroundColor = '';
    this.properties.conditionalStyleBorderColor = '';
    this.properties.conditionalStyleBorderStyle = '';
    this.properties.conditionalStyleBorderWidth = 0;
    this.properties.conditionalStyleCornerStyle = 'square';
    this.properties.conditionalStyleBorderRadius = 8;
    this.properties.conditionalStyleFontFamily = '';
    this.properties.conditionalStyleFontSize = '';
    this.properties.conditionalStyleFontStyle = '';
    this.properties.conditionalStyleFontWeight = '';
    this.properties.conditionalStyleTextAlign = '';
    this.properties.conditionalStyleSelectedIndex = '';
    this._conditionalStyleDesignerRevision += 1;
  }

  private handleNewConditionalStyle(): void {
    this._isEditingConditionalStyle = false;
    this.resetConditionalStyleDesigner();
    this._conditionalStyleDesignerMessage = strings.PropConditionalStyleNewSuccess;
    this.context.propertyPane.refresh();
  }

  private handleAddConditionalStyleCondition(): void {
    try {
      var nextEntry = this.createConditionalStyleEntryFromDesigner();
      var existing = this.parseConditionalStyleJsonArray(this.properties.conditionalStyleJson);
      existing.push(nextEntry);
      this.properties.conditionalStyleJson = JSON.stringify(existing, null, 2);
      this.resetConditionalStyleDesigner();
      this._conditionalStyleDesignerMessage = strings.PropConditionalStyleAddSuccess;
      this._conditionalStyleJsonValidationMessage = strings.JsonValidationSuccess;
    } catch (error) {
      this._conditionalStyleDesignerMessage = error && error.message ? error.message : strings.PropConditionalStyleActionFailed;
    }

    this.context.propertyPane.refresh();
  }

  private handleLoadSelectedConditionalStyleCondition(): void {
    try {
      var index = parseInt(String(this.properties.conditionalStyleSelectedIndex || ''), 10);
      var existing = this.parseConditionalStyleJsonArray(this.properties.conditionalStyleJson);
      if (isNaN(index) || index < 0 || index >= existing.length) {
        this._conditionalStyleDesignerMessage = strings.PropConditionalStyleSelectValid;
        this.context.propertyPane.refresh();
        return;
      }

      var selected = existing[index] || {};
      var selectedStyle = selected.style || {};
      this.properties.conditionalStyleRuleName = String(selected.rule || '');
      this.properties.conditionalStyleScope = (String(selected.scope || 'row').toLowerCase() as any);
      this.properties.conditionalStyleApplyField = String(selected.applyField || '');
      this.properties.conditionalStyleConditionField = String(selected.conditionField || '');
      this.properties.conditionalStyleConditionOperator = (String(selected.operator || 'eq').toLowerCase() as any);
      this.properties.conditionalStyleConditionLogical = (String(selected.logical || 'and').toLowerCase() as any);
      this.properties.conditionalStyleConditionValueType = String(selected.valueType || '').toLowerCase() === 'expression' ? 'expression' : 'static';
      this.properties.conditionalStyleEnabled = selected.enabled !== false;
      this.properties.conditionalStylePriority = String(selected.priority === undefined || selected.priority === null ? 100 : selected.priority);
      this.properties.conditionalStyleConditionValue = String(selected.value === undefined || selected.value === null ? '' : selected.value);
      this.properties.conditionalStyleBackgroundColor = String(selectedStyle.backgroundColor || '');
      this.properties.conditionalStyleForegroundColor = String(selectedStyle.color || '');
      this.properties.conditionalStyleBorderColor = String(selectedStyle.borderColor || '');
      this.properties.conditionalStyleBorderStyle = String(selectedStyle.borderStyle || '');
      this.properties.conditionalStyleBorderWidth = Number(selectedStyle.borderWidth || 0);
      this.properties.conditionalStyleBorderRadius = Number(selectedStyle.borderRadius || 0);
      this.properties.conditionalStyleCornerStyle = this.properties.conditionalStyleBorderRadius > 0 ? 'rounded' : 'square';
      this.properties.conditionalStyleFontFamily = String(selectedStyle.fontFamily || '');
      this.properties.conditionalStyleFontSize = String(selectedStyle.fontSize || '');
      this.properties.conditionalStyleFontStyle = String(selectedStyle.fontStyle || '');
      this.properties.conditionalStyleFontWeight = String(selectedStyle.fontWeight || '');
      this.properties.conditionalStyleTextAlign = String(selectedStyle.textAlign || '');
      this._isEditingConditionalStyle = true;
      this._conditionalStyleDesignerRevision += 1;
      this._conditionalStyleDesignerMessage = strings.PropConditionalStyleLoadSuccess;
      if (this.properties.conditionalStyleConditionValueType !== 'expression' && this.isLookupTypeField(this.properties.conditionalStyleConditionField)) {
        this.handleLoadConditionalStyleLookupItems();
      }
    } catch (error) {
      this._conditionalStyleDesignerMessage = error && error.message ? error.message : strings.PropConditionalStyleActionFailed;
    }

    this.context.propertyPane.refresh();
  }

  private handleUpdateSelectedConditionalStyleCondition(): void {
    try {
      var index = parseInt(String(this.properties.conditionalStyleSelectedIndex || ''), 10);
      var existing = this.parseConditionalStyleJsonArray(this.properties.conditionalStyleJson);
      if (isNaN(index) || index < 0 || index >= existing.length) {
        this._conditionalStyleDesignerMessage = strings.PropConditionalStyleSelectValid;
        this.context.propertyPane.refresh();
        return;
      }

      existing[index] = this.createConditionalStyleEntryFromDesigner();
      this.properties.conditionalStyleJson = JSON.stringify(existing, null, 2);
      this._conditionalStyleDesignerMessage = strings.PropConditionalStyleUpdateSuccess;
      this._conditionalStyleJsonValidationMessage = strings.JsonValidationSuccess;
    } catch (error) {
      this._conditionalStyleDesignerMessage = error && error.message ? error.message : strings.PropConditionalStyleActionFailed;
    }

    this.context.propertyPane.refresh();
  }

  private handleRemoveSelectedConditionalStyleCondition(): void {
    try {
      var index = parseInt(String(this.properties.conditionalStyleSelectedIndex || ''), 10);
      var existing = this.parseConditionalStyleJsonArray(this.properties.conditionalStyleJson);
      if (isNaN(index) || index < 0 || index >= existing.length) {
        this._conditionalStyleDesignerMessage = strings.PropConditionalStyleSelectValid;
        this.context.propertyPane.refresh();
        return;
      }

      existing.splice(index, 1);
      this.properties.conditionalStyleJson = JSON.stringify(existing, null, 2);
      this._isEditingConditionalStyle = false;
      this.resetConditionalStyleDesigner();
      this._conditionalStyleDesignerMessage = strings.PropConditionalStyleRemoveSuccess;
      this._conditionalStyleJsonValidationMessage = existing.length === 0 ? strings.JsonValidationEmpty : strings.JsonValidationSuccess;
    } catch (error) {
      this._conditionalStyleDesignerMessage = error && error.message ? error.message : strings.PropConditionalStyleActionFailed;
    }

    this.context.propertyPane.refresh();
  }

  private handleMoveConditionalStyleConditionUp(): void {
    try {
      var index = parseInt(String(this.properties.conditionalStyleSelectedIndex || ''), 10);
      var existing = this.parseConditionalStyleJsonArray(this.properties.conditionalStyleJson);
      if (isNaN(index) || index <= 0 || index >= existing.length) {
        this._conditionalStyleDesignerMessage = strings.PropConditionalStyleMoveBoundary;
        this.context.propertyPane.refresh();
        return;
      }

      var current = existing[index];
      existing[index] = existing[index - 1];
      existing[index - 1] = current;
      this.properties.conditionalStyleJson = JSON.stringify(existing, null, 2);
      this.properties.conditionalStyleSelectedIndex = String(index - 1);
      this._conditionalStyleDesignerMessage = strings.PropConditionalStyleMoveUpSuccess;
      this._conditionalStyleJsonValidationMessage = strings.JsonValidationSuccess;
    } catch (error) {
      this._conditionalStyleDesignerMessage = error && error.message ? error.message : strings.PropConditionalStyleActionFailed;
    }

    this.context.propertyPane.refresh();
  }

  private handleMoveConditionalStyleConditionDown(): void {
    try {
      var index = parseInt(String(this.properties.conditionalStyleSelectedIndex || ''), 10);
      var existing = this.parseConditionalStyleJsonArray(this.properties.conditionalStyleJson);
      if (isNaN(index) || index < 0 || index >= existing.length - 1) {
        this._conditionalStyleDesignerMessage = strings.PropConditionalStyleMoveBoundary;
        this.context.propertyPane.refresh();
        return;
      }

      var current = existing[index];
      existing[index] = existing[index + 1];
      existing[index + 1] = current;
      this.properties.conditionalStyleJson = JSON.stringify(existing, null, 2);
      this.properties.conditionalStyleSelectedIndex = String(index + 1);
      this._conditionalStyleDesignerMessage = strings.PropConditionalStyleMoveDownSuccess;
      this._conditionalStyleJsonValidationMessage = strings.JsonValidationSuccess;
    } catch (error) {
      this._conditionalStyleDesignerMessage = error && error.message ? error.message : strings.PropConditionalStyleActionFailed;
    }

    this.context.propertyPane.refresh();
  }

  private handleResetConditionalStyleJson(): void {
    this.properties.conditionalStyleJson = '';
    this._isEditingConditionalStyle = false;
    this.resetConditionalStyleDesigner();
    this._conditionalStyleJsonValidationMessage = strings.JsonValidationEmpty;
    this._conditionalStyleDesignerMessage = strings.PropConditionalStyleResetSuccess;
    this.context.propertyPane.refresh();
  }

  private initializeDynamicDataSource(): void {
    this._dynamicDataSourceManager = (this.context as any).dynamicDataSourceManager || (this.context as any)._dynamicDataSourceManager;
    this.logDiagnostic('Initializing dynamic data source manager. Available=' + String(!!this._dynamicDataSourceManager));
    if (this._dynamicDataSourceManager && this._dynamicDataSourceManager.initializeSource) {
      this._dynamicDataSourceManager.initializeSource(this);
    } else if (this._dynamicDataSourceManager && this._dynamicDataSourceManager.registerSource) {
      this._dynamicDataSourceManager.registerSource(this);
    }
  }

  private notifyDynamicSourceChanged(): void {
    if (!this._dynamicDataSourceManager) {
      return;
    }

    if (this._dynamicDataSourceManager.notifySourceChanged) {
      this._dynamicDataSourceManager.notifySourceChanged();
    } else if (this._dynamicDataSourceManager.notifyDataChanged) {
      this._dynamicDataSourceManager.notifyDataChanged();
    }
  }

  private notifyDynamicData(propertyId: string): void {
    if (!this._dynamicDataSourceManager) {
      return;
    }

    var hasNotified = false;

    if (this._dynamicDataSourceManager.notifyPropertyChanged) {
      this._dynamicDataSourceManager.notifyPropertyChanged(propertyId);
      hasNotified = true;
    }

    if (this._dynamicDataSourceManager.notifySourceChanged) {
      this._dynamicDataSourceManager.notifySourceChanged();
      hasNotified = true;
    }

    if (!hasNotified && this._dynamicDataSourceManager.notifyDataChanged) {
      this._dynamicDataSourceManager.notifyDataChanged();
    }
  }

  private handleSelectionChange(itemId: number, mode: string): void {
    this._selectedItemId = itemId > 0 ? itemId : 0;
    this._selectedMode = mode || 'view';
    this.logDiagnostic('Selection changed. itemId=' + String(this._selectedItemId) + ', mode=' + String(this._selectedMode));
    this.notifyDynamicData('selectedItemId');
    this.notifyDynamicData('selectedMode');
    this.render();
  }

  private handleFilteredCountChange(count: number): void {
    this._searchResultCount = count;
    this.notifyDynamicData('searchResultCount');
  }

  private async getJsonWithAcceptFallback(url: string): Promise<any> {
    var response = await this.context.spHttpClient.get(
      url,
      SPHttpClient.configurations.v1,
      {
        cache: 'no-store',
        headers: {
          'Cache-Control': 'no-cache, no-store',
          Pragma: 'no-cache'
        }
      }
    );

    if (!response.ok) {
      response = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        {
          cache: 'no-store',
          headers: {
            Accept: 'application/json;odata=verbose',
            'Cache-Control': 'no-cache, no-store',
            Pragma: 'no-cache'
          }
        }
      );
    }

    if (!response.ok) {
      response = await this.context.spHttpClient.get(
        url,
        SPHttpClient.configurations.v1,
        {
          cache: 'no-store',
          headers: {
            Accept: 'application/json;odata=nometadata',
            'Cache-Control': 'no-cache, no-store',
            Pragma: 'no-cache'
          }
        }
      );
    }

    if (!response.ok) {
      throw new Error('Request failed. HTTP ' + String(response.status) + ' ' + response.statusText);
    }

    return response.json();
  }

  private async loadLists(): Promise<void> {
    try {
      var webUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      this.logDiagnostic('Loading lists from web URL: ' + webUrl);
      var data = await this.getJsonWithAcceptFallback(
        webUrl + "/_api/web/lists?$select=Title,Hidden,BaseTemplate,EnableVersioning&$filter=Hidden eq false"
      );
      var lists = data && data.value ? data.value : [];

      if (!lists || lists.length === 0) {
        lists = data && data.d && data.d.results ? data.d.results : [];
      }

      var versioningEnabledByListName: { [listName: string]: boolean } = {};
      this._lists = lists.map(function(list: any) {
        versioningEnabledByListName[String(list.Title || '').toLowerCase()] = list.EnableVersioning === true;
        return {
          key: list.Title,
          text: list.Title
        };
      });
      this._versioningEnabledByListName = versioningEnabledByListName;
      this.logDiagnostic('Loaded lists successfully. Count=' + String(this._lists.length));
      this.context.propertyPane.refresh();
    } catch (error) {
      this.logDiagnostic('Failed to load lists: ' + (error && error.message ? error.message : String(error)));
      this._lists = [];
      this._versioningEnabledByListName = {};
    }
  }

  private isSelectedListVersioningEnabled(): boolean {
    var listName = String(this.properties.listName || '').trim().toLowerCase();
    return !!listName && this._versioningEnabledByListName[listName] === true;
  }

  private async loadSiteGroups(): Promise<void> {
    try {
      var webUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      var data = await this.getJsonWithAcceptFallback(
        webUrl + '/_api/web/sitegroups?$select=Id,Title&$orderby=Title'
      );
      var groups = data && data.value ? data.value : [];
      if (!groups || groups.length === 0) {
        groups = data && data.d && data.d.results ? data.d.results : [];
      }
      this._siteGroups = groups.map(function(group: any) {
        return { key: String(group.Id), text: String(group.Title || group.Id) };
      });
      this.context.propertyPane.refresh();
    } catch (error) {
      this.logDiagnostic('Failed to load SharePoint groups: ' + (error && error.message ? error.message : String(error)));
      this._siteGroups = [];
    }
  }

  private getTargetPageOptions(): IDropdownOption[] {
    var options = this._sitePages.length > 0
      ? this._sitePages.slice()
      : [{ key: '__defaultForm__', text: strings.PropLinkTargetDefaultFormOption }];
    var configuredUrl = String(this.properties.linkTargetPageUrl || '').trim();
    if (configuredUrl && configuredUrl !== '__defaultForm__'
      && !options.some(function(option: IDropdownOption) { return String(option.key) === configuredUrl; })) {
      options.push({ key: configuredUrl, text: configuredUrl + ' (' + strings.PropLinkTargetSavedUrlLabel + ')' });
    }
    return options;
  }

  private async loadSitePages(): Promise<void> {
    try {
      var webUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      var libraryData = await this.getJsonWithAcceptFallback(
        webUrl + '/_api/web/lists?$select=Id,Title,BaseTemplate&$filter=(BaseTemplate eq 119 or BaseTemplate eq 850)'
      );
      var libraries = libraryData && libraryData.value ? libraryData.value
        : (libraryData && libraryData.d && libraryData.d.results ? libraryData.d.results : []);
      var pageOptionsByUrl: { [url: string]: IDropdownOption } = {};
      for (var libraryIndex = 0; libraryIndex < libraries.length; libraryIndex += 1) {
        var libraryId = String(libraries[libraryIndex].Id || '').replace(/[{}]/g, '');
        if (!libraryId) {
          continue;
        }
        try {
          var data = await this.getJsonWithAcceptFallback(
            webUrl + "/_api/web/lists(guid'" + libraryId
            + "')/items?$select=File/Name,File/ServerRelativeUrl&$expand=File&$top=5000"
          );
          var pages = data && data.value ? data.value
            : (data && data.d && data.d.results ? data.d.results : []);
          pages.filter(function(page: any) {
            return page.File && page.File.ServerRelativeUrl
              && /\.aspx(?:$|[?#])/i.test(String(page.File.ServerRelativeUrl));
          }).forEach(function(page: any) {
            var fileRef = String(page.File.ServerRelativeUrl);
            var title = String(page.File.Name || fileRef);
            pageOptionsByUrl[fileRef.toLowerCase()] = { key: fileRef, text: title + ' (' + fileRef + ')' };
          });
        } catch (pageError) {
          this.logDiagnostic('Failed to load pages from library "' + String(libraries[libraryIndex].Title || '') + '": '
            + String(pageError && pageError.message ? pageError.message : pageError));
        }
      }
      var defaultPageOptions: IDropdownOption[] = [
        { key: '__defaultForm__', text: strings.PropLinkTargetDefaultFormOption }
      ];
      this._sitePages = defaultPageOptions
        .concat(Object.keys(pageOptionsByUrl).map(function(url: string) { return pageOptionsByUrl[url]; })
          .sort(function(left: IDropdownOption, right: IDropdownOption) {
            return String(left.text).localeCompare(String(right.text));
          }));
      this.context.propertyPane.refresh();
    } catch (error) {
      this.logDiagnostic('Failed to load Site Pages: ' + (error && error.message ? error.message : String(error)));
      this._sitePages = [{ key: '__defaultForm__', text: strings.PropLinkTargetDefaultFormOption }];
      this.context.propertyPane.refresh();
    }
  }

  private async loadViews(listName: string): Promise<void> {
    try {
      var webUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      this.logDiagnostic('Loading views for list: ' + String(listName));
      var data = await this.getJsonWithAcceptFallback(
        webUrl + "/_api/web/lists/getByTitle('" + escapeODataText(listName) + "')/views?$select=Id,Title,DefaultView"
      );
      var views = data && data.value ? data.value : [];

      if (!views || views.length === 0) {
        views = data && data.d && data.d.results ? data.d.results : [];
      }

      this._views = views.map(function(view: any) {
        return {
          key: String(view.Id),
          text: view.Title,
          isDefault: view.DefaultView === true
        };
      });

      if (!this.properties.viewId && this._views.length > 0) {
        for (var i = 0; i < this._views.length; i += 1) {
          if (this._views[i].isDefault) {
            this.properties.viewId = String(this._views[i].key);
            break;
          }
        }
        if (!this.properties.viewId) {
          this.properties.viewId = String(this._views[0].key);
        }
        this.logDiagnostic('Auto-selected default viewId=' + String(this.properties.viewId));
      }

      if (this.properties.viewId && (!this.properties.viewColumns || this.properties.viewColumns.length === 0)) {
        await this.loadViewColumns(listName, this.properties.viewId);
      }

      this.logDiagnostic('Loaded views successfully. Count=' + String(this._views.length));
      this.context.propertyPane.refresh();
      this.render();
    } catch (error) {
      this.logDiagnostic('Failed to load views for list ' + String(listName) + ': ' + (error && error.message ? error.message : String(error)));
      this._views = [];
      this.context.propertyPane.refresh();
    }
  }

  private async loadViewColumns(listName: string, viewId: string): Promise<void> {
    if (!listName || !viewId) {
      this.properties.viewColumns = [];
      this.context.propertyPane.refresh();
      this.render();
      return;
    }

    try {
      var webUrl = this.context.pageContext.web.absoluteUrl.replace(/\/$/, '');
      var listPath = "/_api/web/lists/getByTitle('" + escapeODataText(listName) + "')";
      var normalizedViewId = String(viewId).replace(/[{}]/g, '');
      var viewData = await this.getJsonWithAcceptFallback(
        webUrl + listPath + "/views/getById('" + encodeURIComponent(normalizedViewId) + "')/ViewFields"
      );
      var viewFields = normalizeStringCollection(viewData && viewData.value);
      if (viewFields.length === 0) {
        viewFields = normalizeStringCollection(viewData && viewData.Items);
      }
      if (viewFields.length === 0) {
        viewFields = normalizeStringCollection(viewData && viewData.d && viewData.d.Items);
      }

      var fieldData = await this.getJsonWithAcceptFallback(webUrl + listPath + "/fields?$select=InternalName,Title");
      var fields = fieldData && fieldData.value ? fieldData.value : [];
      if (!fields || fields.length === 0) {
        fields = fieldData && fieldData.d && fieldData.d.results ? fieldData.d.results : [];
      }
      var titleByName: { [fieldName: string]: string } = {};
      fields.forEach(function(field: any) {
        var internalName = String(field.InternalName || '');
        if (internalName) {
          titleByName[internalName] = String(field.Title || internalName);
        }
      });

      if (this.properties.listName !== listName || this.properties.viewId !== viewId) {
        return;
      }

      this.properties.viewColumns = viewFields.map(function(fieldName: string) {
        return {
          fieldName: fieldName,
          displayName: titleByName[fieldName] || fieldName,
          width: ''
        };
      });
      this.logDiagnostic('Initialized view column collection. Count=' + String(this.properties.viewColumns.length));
      this.context.propertyPane.refresh();
      this.render();
    } catch (error) {
      this.properties.viewColumns = [];
      this.context.propertyPane.refresh();
      this.render();
      this.logDiagnostic('Failed to initialize columns for view ' + viewId + ': ' + (error && error.message ? error.message : String(error)));
    }
  }

  private logDiagnostic(message: string): void {
    if (this.properties.enableDiagnostics === false) {
      return;
    }

    console.log('[GridControlWebPart] ' + message);
  }
}