import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  BaseClientSideWebPart, IPropertyPaneConfiguration, PropertyPaneButton, PropertyPaneButtonType, PropertyPaneCheckbox, PropertyPaneDropdown,
  PropertyPaneLabel, PropertyPaneTextField, IPropertyPaneCustomFieldProps, IPropertyPaneField, PropertyPaneFieldType
} from '@microsoft/sp-webpart-base';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { Manager, IManagerSetupState } from './components/Manager';
import { SharePointStore } from './SharePointStore';
import { DeploymentEnvironment } from './engine';
import { AccessPrincipal, HostingPage } from './managerAccess';
import { ManagerAccessPane } from './components/ManagerAccessPane';
import { IssueAccessPane } from './components/IssueAccessPane';
import { IssuesPanel } from './components/IssuesPanel';
import { ManagerGroupsResult, ManagerGroupKind } from './ManagerGroups';
import { ManagerGroupMembers } from './components/ManagerGroupMembers';
import { MakerStorageSettings } from './components/MakerStorageSettings';
import { targetManagementButton } from './components/TargetManagement';

const packageSolutionConfig: { solution: { version: string } } = require('../../../config/package-solution.json');

export interface IInfrastructureProperties {
  targetWebUrl: string;
  managerPrefix: string;
  definitionsLibrary: string;
  enableDiagnostics?: boolean;
  buttonDisplayMode?: string;
  useSiteTheme?: boolean;
  minimumHeight?: string;
  environmentType?: DeploymentEnvironment;
  managerAccessPrincipals?: AccessPrincipal[];
  managerRestrictPage?: boolean;
  issueReporterMode?: boolean;
  issueReporterPrincipals?: AccessPrincipal[];
  issueRestrictPage?: boolean;
  automaticGroups?: ManagerGroupsResult;
  automaticGroupsScope?: string;
}

export default class SolutionInfrastructureWebPart extends BaseClientSideWebPart<IInfrastructureProperties> {
  private store: SharePointStore;
  private settingsKey: string;
  private manager: Manager;
  private setupState: IManagerSetupState = { busy: true, dirty: false, connected: false, locked: false, canRepairCreation: false };

  private onSetupStateChanged(state: IManagerSetupState): void {
    this.setupState = state;
    this.context.propertyPane.refresh();
  }

  private logDiagnostic(message: string): void {
    if (this.properties.enableDiagnostics === false) { return; }
    console.log('[SolutionInfrastructureWebPart] ' + message);
  }

  public render(): void {
    const prefix = this.properties.managerPrefix || 'SIM';
    const settings = JSON.stringify([this.properties.targetWebUrl, prefix, this.properties.definitionsLibrary, this.properties.enableDiagnostics, this.properties.environmentType, this.properties.issueReporterMode]);
    try {
      if (!this.store || settings !== this.settingsKey) {
        this.setupState = { busy: true, dirty: false, connected: false, locked: false, canRepairCreation: false };
        this.store = new SharePointStore(this.context.spHttpClient, this.properties.targetWebUrl || this.context.pageContext.web.absoluteUrl,
          prefix, this.properties.definitionsLibrary || prefix + 'Definitions', this.properties.enableDiagnostics !== false, this.properties.environmentType);
        this.settingsKey = settings;
        this.logDiagnostic('Connected target configuration: ' + this.store.webUrl);
      }
      if (this.properties.issueReporterMode) {
        this.manager = undefined;
        this.setupState = { busy: false, dirty: false, connected: false, locked: false, canRepairCreation: false };
        ReactDom.render(React.createElement(IssuesPanel, { key: settings, store: this.store.issues,
          reporterMode: true, useSiteTheme: this.properties.useSiteTheme === true,
          buttonDisplayMode: this.properties.buttonDisplayMode || 'iconText' }), this.domElement);
        return;
      }
      const heightError = this.validateMinimumHeight(this.properties.minimumHeight);
      if (heightError) { throw new Error(heightError); }
      const minimumHeight = this.properties.minimumHeight && this.properties.minimumHeight.trim();
      ReactDom.render(React.createElement(Manager, {
        key: settings, store: this.store, buttonDisplayMode: this.properties.buttonDisplayMode || 'iconText',
        enableDiagnostics: this.properties.enableDiagnostics !== false,
        useSiteTheme: this.properties.useSiteTheme === true,
        minimumHeight: minimumHeight ? minimumHeight + 'px' : undefined,
        ref: (manager: Manager) => { this.manager = manager; },
        onSetupStateChanged: (state: IManagerSetupState) => this.onSetupStateChanged(state),
        onOpenSettings: () => this.context.propertyPane.open()
      }), this.domElement);
    } catch (error) {
      console.error('[SolutionInfrastructureWebPart] Invalid manager configuration.', error);
      ReactDom.unmountComponentAtNode(this.domElement);
      this.manager = undefined;
      this.setupState = { busy: false, dirty: false, connected: false, locked: false, canRepairCreation: false };
      this.domElement.textContent = error.message || String(error);
      this.context.propertyPane.refresh();
    }
  }

  protected onDispose(): void { ReactDom.unmountComponentAtNode(this.domElement); }
  protected get title(): string { return 'SPS ' + strings.Title; }
  protected get dataVersion(): Version { return Version.parse('1.0'); }
  private getWebPartVersion(): string { return packageSolutionConfig.solution.version || this.context.manifest.version; }
  private validateMinimumHeight(value: string): string {
    return value === undefined || typeof value === 'string' && /^\s*\d*\s*$/.test(value) && isFinite(Number(value)) ?
      '' : strings.MinimumHeightInvalid;
  }

  private hostingPage(): HostingPage {
    const context = this.context.pageContext;
    if (!this.store || !context.list || !context.listItem || !context.site ||
      context.web.absoluteUrl.replace(/\/$/, '').toLowerCase() !== this.store.webUrl.toLowerCase()) { return undefined; }
    return { webUrl: context.web.absoluteUrl, listId: context.list.id.toString(), itemId: context.listItem.id, url: context.site.serverRequestPath };
  }

  private groupScope(): string { return JSON.stringify([this.store.webUrl, this.store.prefix, this.store.definitionsName]); }
  private groupMappings(): { [kind: string]: number } {
    return this.properties.automaticGroups && this.properties.automaticGroupsScope === this.groupScope() ?
      { managers: this.properties.automaticGroups.managers.id, reporters: this.properties.automaticGroups.reporters.id } : {};
  }
  private groupsInitialized(result: ManagerGroupsResult, changeCallback?: (property?: string, value?: Object) => void): void {
    const append = (values: AccessPrincipal[], group: AccessPrincipal): AccessPrincipal[] =>
      values.filter(value => value.id !== group.id || value.webUrl !== group.webUrl).concat([group]);
    this.properties.managerAccessPrincipals = append(this.properties.managerAccessPrincipals || [], result.managers);
    this.properties.issueReporterPrincipals = append(this.properties.issueReporterPrincipals || [], result.reporters);
    this.properties.automaticGroups = result; this.properties.automaticGroupsScope = this.groupScope();
    if (changeCallback) {
      changeCallback('managerAccessPrincipals', this.properties.managerAccessPrincipals);
      changeCallback('issueReporterPrincipals', this.properties.issueReporterPrincipals);
      changeCallback('automaticGroups', result); changeCallback('automaticGroupsScope', this.properties.automaticGroupsScope);
    }
    this.context.propertyPane.refresh();
  }
  private groupMembersField(kind: ManagerGroupKind, disabled: boolean): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
    return { type: PropertyPaneFieldType.Custom, targetProperty: 'automaticGroups', properties: {
      key: 'members-' + kind,
      onRender: (element: HTMLElement): void => {
        if (!this.store) { element.textContent = strings.AccessInvalidTarget; return; }
        const selected = this.properties.automaticGroupsScope === this.groupScope() && this.properties.automaticGroups ?
          this.properties.automaticGroups[kind] : undefined;
        ReactDom.render(React.createElement(ManagerGroupMembers, {
          key: this.groupScope() + kind + JSON.stringify(selected), groups: this.store.groups, kind, selected, disabled,
          renderButton: (label: string, icon: string, action: () => void, blocked: boolean = false): JSX.Element => {
            const mode = this.properties.buttonDisplayMode || 'iconText';
            return React.createElement('button', { type: 'button', title: label, 'aria-label': label, onClick: action, disabled: blocked,
              className: 'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '') },
              mode === 'text' ? label : React.createElement('span', { className: 'gc-command-content' },
                React.createElement('i', { className: 'ms-Icon ms-Icon--' + icon, 'aria-hidden': true }),
                React.createElement('span', { className: mode === 'icon' ? 'gc-visually-hidden' : '' }, label)));
          }
        }), element);
      },
      onDispose: (element: HTMLElement): void => { ReactDom.unmountComponentAtNode(element); }
    } };
  }

  private accessField(disabled: boolean): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
    return {
      type: PropertyPaneFieldType.Custom, targetProperty: 'managerAccessPrincipals',
      properties: {
        key: 'manager-storage-access',
        onRender: (element: HTMLElement, context?: Object, changeCallback?: (property?: string, value?: Object) => void): void => {
          if (!this.store) { element.textContent = strings.AccessInvalidTarget; return; }
          ReactDom.render(React.createElement(ManagerAccessPane, {
            key: this.settingsKey, access: this.store.access, principals: this.properties.managerAccessPrincipals || [],
            restrictPage: this.properties.managerRestrictPage === true, hostingPage: this.hostingPage(), disabled,
            connected: this.setupState.connected, buttonDisplayMode: this.properties.buttonDisplayMode || 'iconText',
            groups: this.store.groups, groupMappings: this.groupMappings(),
            onGroupsInitialized: (result: ManagerGroupsResult) => this.groupsInitialized(result, changeCallback),
            onChange: (principals: AccessPrincipal[], restrictPage: boolean) => {
              this.properties.managerAccessPrincipals = principals; this.properties.managerRestrictPage = restrictPage;
              if (changeCallback) { changeCallback('managerAccessPrincipals', principals); changeCallback('managerRestrictPage', restrictPage); }
              this.context.propertyPane.refresh();
            },
            run: (action: () => Promise<void>, refresh?: boolean) => this.manager.runStorageSetup(action, refresh),
            initialize: () => this.store.initialize()
          }), element);
        },
        onDispose: (element: HTMLElement): void => { ReactDom.unmountComponentAtNode(element); }
      }
    };
  }

  private issueAccessField(disabled: boolean): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
    return { type: PropertyPaneFieldType.Custom, targetProperty: 'issueReporterPrincipals', properties: {
      key: 'issue-storage-access',
      onRender: (element: HTMLElement, context?: Object, changeCallback?: (property?: string, value?: Object) => void): void => {
        if (!this.store) { element.textContent = strings.AccessInvalidTarget; return; }
        ReactDom.render(React.createElement(IssueAccessPane, {
          key: this.settingsKey + JSON.stringify(this.properties.managerAccessPrincipals || []),
          store: this.store.issues, operators: this.properties.managerAccessPrincipals || [], reporters: this.properties.issueReporterPrincipals || [],
          restrictPage: this.properties.issueRestrictPage === true,
          hostingPage: this.properties.issueReporterMode ? this.hostingPage() : undefined, disabled,
          buttonDisplayMode: this.properties.buttonDisplayMode || 'iconText',
          groups: this.store.groups, groupMappings: this.groupMappings(),
          onGroupsInitialized: (result: ManagerGroupsResult) => this.groupsInitialized(result, changeCallback),
          onChange: (principals: AccessPrincipal[], restrictPage: boolean) => {
            this.properties.issueReporterPrincipals = principals; this.properties.issueRestrictPage = restrictPage;
            if (changeCallback) { changeCallback('issueReporterPrincipals', principals); changeCallback('issueRestrictPage', restrictPage); }
            this.context.propertyPane.refresh();
          }
        }), element);
      },
      onDispose: (element: HTMLElement): void => { ReactDom.unmountComponentAtNode(element); }
    } };
  }

  private makerStorageField(disabled: boolean): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
    return { type: PropertyPaneFieldType.Custom, targetProperty: 'sharedMakerStorage', properties: {
      key: 'sharedMakerStorage',
      onRender: (element: HTMLElement): void => {
        if (!this.store || !this.manager) { element.textContent = strings.NotInitialized; return; }
        ReactDom.render(React.createElement(MakerStorageSettings, {
          key: this.settingsKey, store: this.store, disabled,
          execute: (action: () => Promise<void>) => this.manager.runStorageSetup(action, false),
          renderButton: (label: string, icon: string, action: () => void, blocked?: boolean) =>
            targetManagementButton(label, icon, action, disabled || blocked, this.properties.buttonDisplayMode || 'iconText')
        }), element);
      },
      onDispose: (element: HTMLElement): void => { ReactDom.unmountComponentAtNode(element); }
    } };
  }
  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const settingsDisabled = this.setupState.busy || this.setupState.dirty || this.setupState.locked;
    const disabled = !this.manager || settingsDisabled;
    const defaultDefinitionsLibrary = (this.properties.managerPrefix || 'SIM') + 'Definitions';
    return {
      pages: [{
        header: { description: '' },
        groups: [
          { groupName: strings.Version + this.getWebPartVersion(), groupFields: [PropertyPaneLabel('propertyPaneVersionInfo', { text: ' ' })] },
          { groupName: strings.Settings, groupFields: [
            PropertyPaneTextField('targetWebUrl', { label: strings.TargetWeb, disabled: settingsDisabled }),
            PropertyPaneTextField('managerPrefix', { label: strings.Prefix, disabled: settingsDisabled }),
            PropertyPaneTextField('definitionsLibrary', { label: strings.Library, disabled: settingsDisabled,
              placeholder: defaultDefinitionsLibrary, description: strings.LibraryHelp.replace('{0}', defaultDefinitionsLibrary) }),
            PropertyPaneCheckbox('issueReporterMode', { text: strings.IssuesReporterMode, checked: this.properties.issueReporterMode === true, disabled: settingsDisabled }),
            PropertyPaneDropdown('environmentType', { label: strings.EnvironmentType, selectedKey: this.properties.environmentType || '', disabled: settingsDisabled,
              options: [{ key: '', text: strings.EnvironmentUnset }, { key: 'Dev', text: strings.EnvironmentDev },
                { key: 'Test', text: strings.EnvironmentTest }, { key: 'Production', text: strings.EnvironmentProduction }] }),
            PropertyPaneLabel('environmentHelp', { text: strings.EnvironmentHelp }),
            PropertyPaneButton('confirmEnvironment', { text: strings.EnvironmentConfirm, ariaLabel: strings.EnvironmentConfirm,
              buttonType: PropertyPaneButtonType.Normal, disabled: disabled || !this.setupState.connected || !this.properties.environmentType,
              onClick: () => { this.manager.configureEnvironment(); } })
          ] },
          { groupName: strings.Setup, groupFields: [
            PropertyPaneLabel('managerSetupStatus', { text: this.setupState.connected ? strings.ManagerReady : strings.NotInitialized }),
            PropertyPaneLabel('managerSetupHelp', { text: strings.SetupWarning }),
            PropertyPaneLabel('managerRepairHelp', { text: strings.RepairCreationHelp }),
            PropertyPaneButton('repairManagerCreation', {
              text: strings.RepairCreation, ariaLabel: strings.RepairCreation, buttonType: PropertyPaneButtonType.Normal,
              disabled: disabled || !this.setupState.canRepairCreation,
              onClick: () => { this.manager.repairCreation(); }
            })
          ] },
          { groupName: strings.AccessSettings, groupFields: [this.groupMembersField('managers', disabled), this.accessField(disabled)] },
          { groupName: strings.MakerSettingsTitle, groupFields: [this.makerStorageField(disabled || !this.setupState.connected)] },
          { groupName: strings.IssuesSecurity, groupFields: [this.groupMembersField('reporters', settingsDisabled), this.issueAccessField(settingsDisabled)] },
          { groupName: strings.Buttons, groupFields: [
            PropertyPaneCheckbox('useSiteTheme', { text: strings.UseSiteTheme, checked: this.properties.useSiteTheme === true, disabled: settingsDisabled }),
            PropertyPaneDropdown('buttonDisplayMode', { label: strings.ButtonDisplayMode, selectedKey: this.properties.buttonDisplayMode || 'iconText',
              options: [{ key: 'text', text: strings.Text }, { key: 'iconText', text: strings.IconText }, { key: 'icon', text: strings.Icon }] })
          ] },
          { groupName: strings.Layout, groupFields: [
            PropertyPaneTextField('minimumHeight', { label: strings.MinimumHeight, description: strings.MinimumHeightHelp,
              disabled: settingsDisabled || this.properties.issueReporterMode === true,
              onGetErrorMessage: (value: string): string => this.validateMinimumHeight(value) })
          ] },
          { groupName: strings.Diagnostics, groupFields: [
            PropertyPaneCheckbox('enableDiagnostics', { text: strings.EnableDiagnostics, checked: this.properties.enableDiagnostics !== false, disabled: settingsDisabled })
          ] }
        ]
      }]
    };
  }
}
