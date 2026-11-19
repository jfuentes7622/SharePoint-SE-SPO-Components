import {
  BaseClientSideWebPart, IPropertyPaneConfiguration, IPropertyPaneCustomFieldProps,
  IPropertyPaneField, PropertyPaneFieldType, PropertyPaneCheckbox, PropertyPaneDropdown,
  PropertyPaneLabel, PropertyPaneSlider, PropertyPaneTextField
} from '@microsoft/sp-webpart-base';
import { SPComponentLoader } from '@microsoft/sp-loader';
import { DisplayMode } from '@microsoft/sp-core-library';
import { PropertyFieldColorPicker, PropertyFieldColorPickerStyle } from '@pnp/spfx-property-controls/lib/PropertyFieldColorPicker';
import * as strings from 'FlowControlStrings';
import { applyOverrideCss } from '../shared/applyOverrideCss';
import {
  IFlowContext, IFlowQueue, IFlowResponse, IFlowStep, createDictionary, createQueue, matchesOperation, runSequence, validateSchemaDefinition
} from '../../../../scripts/flow-control-runtime';
import { EVENT_NAME, IOperationEventDetail } from '../../../../scripts/control-operation-events';

const packageSolutionConfig: any = require('../../../config/package-solution.json');

interface IAccount { homeAccountId: string; }
interface IToken { accessToken: string; account: IAccount; }
interface ITokenRequest { scopes: string[]; account?: IAccount; }
interface IMsalClient {
  initialize(): Promise<void>;
  loginPopup(request: ITokenRequest): Promise<IToken>;
  acquireTokenSilent(request: ITokenRequest): Promise<IToken>;
}
interface IMsalLibrary {
  PublicClientApplication: new (configuration: {
    auth: { clientId: string; authority: string; redirectUri: string };
    cache: { cacheLocation: string };
  }) => IMsalClient;
}
interface ICatalogFlow {
  id: string;
  displayName: string;
  endpoint: string;
  authentication: string;
  schema: { [key: string]: any };
}

export interface IFlowControlWebPartProps {
  steps: IFlowStep[];
  buttonLabel: string;
  buttonDisplayMode: string;
  appearanceMode: string;
  alignment: string;
  buttonTextColor: string;
  buttonBackgroundColor: string;
  buttonBorderColor: string;
  buttonBorderWidth: number;
  buttonFontFamily: string;
  buttonFontSize: number;
  buttonFontStyle: string;
  buttonFontBold: boolean;
  buttonCornerStyle: string;
  buttonCornerRadius: number;
  overrideCssUrl?: string;
  excludeFromTabs?: boolean;
  enableDiagnostics: boolean;
  manualOperation: string;
  manualListName: string;
  manualItemId: number;
  enableEventTriggers: boolean;
  eventSources: string;
  eventSiteUrl: string;
  eventListName: string;
  eventInstanceId: string;
  discoveryUrl: string;
  allowedEndpointOrigins: string;
  signedUrlAcknowledged: boolean;
  cloud: string;
  tenantId: string;
  clientId: string;
  redirectUri: string;
  msalBundleUrl: string;
}

export default class FlowControlWebPart extends BaseClientSideWebPart<IFlowControlWebPartProps> {
  private _theme: any;
  private _rendered: boolean = false;
  private _disposed: boolean = false;
  private _busy: boolean = false;
  private _queue: IFlowQueue;
  private _status: HTMLElement;
  private _runButton: HTMLButtonElement;
  private _signInButton: HTMLButtonElement;
  private _message: string = '';
  private _error: boolean = false;
  private _catalog: ICatalogFlow[] = [];
  private _inputs: { [stepId: string]: { [name: string]: string } } = createDictionary<{ [name: string]: string }>();
  private _msal: IMsalClient;
  private _account: IAccount;
  private _authGeneration: number = 0;
  private _requests: XMLHttpRequest[] = [];
  private _cancelRequests: (() => void)[] = [];
  private _manualCounter: number = 0;
  private _operationHandler: (event: Event) => void;
  private _beforeUnloadHandler: (event: BeforeUnloadEvent) => void;

  protected onInit(): Promise<void> {
    this._queue = createQueue((context: IFlowContext): Promise<void> => this.execute(context),
      (error: Error): void => {
        this.setStatus(error.message, true);
        console.error('[FlowControlWebPart] ' + error.message);
      });
    this._operationHandler = (event: Event): void => {
      if (!this.properties.enableEventTriggers || this.displayMode === DisplayMode.Edit) {
        return;
      }
      const detail: IOperationEventDetail = (event as CustomEvent).detail;
      const filter = {
        sources: String(this.properties.eventSources || '').split(',').map((value: string): string => value.trim()).filter(Boolean),
        siteUrl: this.properties.eventSiteUrl || this.context.pageContext.web.absoluteUrl,
        listName: this.properties.eventListName || '',
        instanceId: this.properties.eventInstanceId || ''
      };
      if (!matchesOperation(detail, filter) || !this.getSteps(detail.operation).length) {
        return;
      }
      const context: IFlowContext = {
        operation: detail.operation, itemId: detail.itemId, siteUrl: detail.siteUrl, listName: detail.listName,
        sourceControl: detail.sourceControl, sourceInstanceId: detail.sourceInstanceId,
        action: detail.action || '', values: detail.values || {}
      };
      detail.waitUntil(this._queue.enqueue(detail.eventId, context));
    };
    this._beforeUnloadHandler = (event: BeforeUnloadEvent): void => {
      if (this._busy) {
        event.preventDefault();
        event.returnValue = strings.KeepOpen;
      }
    };
    window.addEventListener(EVENT_NAME, this._operationHandler);
    window.addEventListener('beforeunload', this._beforeUnloadHandler);
    return this.prepareAuthentication();
  }

  private logDiagnostic(message: string): void {
    if (this.properties.enableDiagnostics !== false) {
      console.log('[FlowControlWebPart] ' + message);
    }
  }

  private setStatus(message: string, error: boolean = false): void {
    this._message = message;
    this._error = error;
    if (this._status) {
      this._status.textContent = message;
      this._status.setAttribute('role', error ? 'alert' : 'status');
      this._status.style.color = error ? '#a80000' : 'inherit';
    }
  }

  private getSteps(operation: string): IFlowStep[] {
    return (this.properties.steps || []).filter((step: IFlowStep): boolean =>
      step.enabled !== false && step.operation === operation);
  }

  private cloudSettings(): { authority: string; audience: string } {
    switch (this.properties.cloud) {
      case 'GCC': return { authority: 'https://login.microsoftonline.com/', audience: 'https://gov.service.flow.microsoft.us/' };
      case 'GCC High': return { authority: 'https://login.microsoftonline.us/', audience: 'https://high.service.flow.microsoft.us/' };
      case 'DoD': return { authority: 'https://login.microsoftonline.us/', audience: 'https://service.flow.appsplatform.us/' };
      case 'Commercial': return { authority: 'https://login.microsoftonline.com/', audience: 'https://service.flow.microsoft.com/' };
      default: throw new Error('Select an explicit supported cloud for Entra authentication.');
    }
  }

  private async prepareAuthentication(): Promise<void> {
    const generation = ++this._authGeneration;
    this._msal = undefined;
    this._account = undefined;
    const hasConfiguration = this.properties.clientId || this.properties.tenantId || this.properties.msalBundleUrl;
    if (!hasConfiguration) {
      return;
    }
    try {
      if (window.location.protocol !== 'https:' || !this.properties.clientId || !this.properties.tenantId
        || !this.properties.redirectUri || !this.properties.msalBundleUrl) {
        throw new Error('Entra requires HTTPS, tenant/client IDs, an approved redirect URI and a browser-ready MSAL bundle.');
      }
      const guid = /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i;
      if (!guid.test(this.properties.clientId) || !guid.test(this.properties.tenantId)) {
        throw new Error('Entra client and tenant IDs must be GUIDs.');
      }
      const bundleUrl = new URL(this.properties.msalBundleUrl, window.location.href);
      const redirect = new URL(this.properties.redirectUri, window.location.href);
      if (bundleUrl.origin !== window.location.origin || redirect.origin !== window.location.origin
        || bundleUrl.protocol !== 'https:' || redirect.protocol !== 'https:') {
        throw new Error('The approved MSAL bundle and redirect page must be hosted on this HTTPS origin.');
      }
      const library = await SPComponentLoader.loadScript<IMsalLibrary>(bundleUrl.href, { globalExportsName: 'msal' });
      if (!library || typeof library.PublicClientApplication !== 'function') {
        throw new Error('The auth asset must be a browser-ready bundle exporting msal.PublicClientApplication, not raw CJS/ESM.');
      }
      const client = new library.PublicClientApplication({
        auth: {
          clientId: this.properties.clientId,
          authority: this.cloudSettings().authority + this.properties.tenantId,
          redirectUri: redirect.href
        },
        cache: { cacheLocation: 'memoryStorage' }
      });
      await client.initialize();
      if (generation !== this._authGeneration || this._disposed) {
        return;
      }
      this._msal = client;
      this.logDiagnostic('Entra public-client authentication initialized. Tokens are not persisted in web part properties.');
    } catch (error) {
      if (generation === this._authGeneration) {
        const message = error && error.message ? error.message : 'Entra authentication initialization failed.';
        this.setStatus(message, true);
        console.error('[FlowControlWebPart] ' + message);
      }
    }
    if (this._rendered && !this._disposed) {
      this.render();
    }
  }

  private signIn(): void {
    if (!this._msal) {
      this.setStatus('Configure and initialize Entra authentication before signing in.', true);
      return;
    }
    const generation = this._authGeneration;
    this._signInButton.disabled = true;
    this._msal.loginPopup({ scopes: [this.cloudSettings().audience + '.default'] }).then((result: IToken): void => {
      if (generation !== this._authGeneration || this._disposed) {
        return;
      }
      if (!result.account) {
        throw new Error('Entra sign-in did not return an account.');
      }
      this._account = result.account;
      this.setStatus('Signed in for flows. Automatic operations can now request tokens silently.');
    }).catch((): void => {
      this.setStatus('Entra sign-in failed or was cancelled. No flow was executed.', true);
      console.error('[FlowControlWebPart] Entra sign-in failed or was cancelled.');
    }).then((): void => {
      if (this._signInButton && !this._disposed) {
        this._signInButton.disabled = false;
      }
    });
  }

  private validateEndpoint(endpoint: string, authentication: string): string {
    const url = new URL(endpoint, window.location.href);
    if (url.username || url.password || url.hash) {
      throw new Error('Flow endpoints cannot contain embedded credentials or fragments.');
    }
    if (authentication === 'windows') {
      if (url.origin !== window.location.origin) {
        throw new Error('Windows-authenticated APIs must be exposed on this SharePoint origin through an authorized proxy.');
      }
    } else {
      if (url.protocol !== 'https:') {
        throw new Error('Direct flow endpoints must use HTTPS.');
      }
      const allowed = String(this.properties.allowedEndpointOrigins || '').split(/[\r\n,]+/)
        .map((value: string): string => value.trim()).filter(Boolean);
      if (allowed.indexOf(url.origin) < 0) {
        throw new Error('The flow endpoint origin must be explicitly listed in Allowed endpoint origins.');
      }
      if (authentication === 'signedUrl' && !this.properties.signedUrlAcknowledged) {
        throw new Error('Acknowledge browser-visible signed URLs before enabling direct signed-URL execution.');
      }
    }
    return url.href;
  }

  private request(endpoint: string, authentication: string, timeoutMs: number, payload?: any): Promise<IFlowResponse> {
    let url: string;
    try {
      url = this.validateEndpoint(endpoint, authentication);
    } catch (error) {
      return Promise.reject(error);
    }
    return new Promise<IFlowResponse>((resolve, reject): void => {
      let settled = false;
      let xhr: XMLHttpRequest;
      let timer: number;
      let cancel: () => void;
      const finish = (error?: Error, response?: IFlowResponse): void => {
        if (settled) {
          return;
        }
        settled = true;
        window.clearTimeout(timer);
        const cancelIndex = this._cancelRequests.indexOf(cancel);
        if (cancelIndex >= 0) {
          this._cancelRequests.splice(cancelIndex, 1);
        }
        const requestIndex = this._requests.indexOf(xhr);
        if (requestIndex >= 0) {
          this._requests.splice(requestIndex, 1);
        }
        if (error) {
          if (xhr) {
            xhr.abort();
          }
          reject(error);
        } else {
          resolve(response);
        }
      };
      cancel = (): void => finish(new Error('FlowControl was disposed; in-flight server work may still continue.'));
      this._cancelRequests.push(cancel);
      timer = window.setTimeout((): void => finish(new Error('Flow request timed out. Completion is unknown; later steps were not started.')), timeoutMs);
      let tokenPromise: Promise<string> = Promise.resolve('');
      if (authentication === 'entra') {
        if (!this._msal || !this._account) {
          finish(new Error('Sign in for flows before triggering this operation.'));
          return;
        }
        tokenPromise = this._msal.acquireTokenSilent({
          scopes: [this.cloudSettings().audience + '.default'], account: this._account
        }).then((result: IToken): string => {
          if (!result.accessToken) {
            throw new Error('No access token was returned.');
          }
          return result.accessToken;
        });
      }
      tokenPromise.then((token: string): void => {
        if (settled || this._disposed) {
          return;
        }
        xhr = new XMLHttpRequest();
        this._requests.push(xhr);
        xhr.open(payload === undefined ? 'GET' : 'POST', url, true);
        xhr.withCredentials = authentication === 'windows';
        xhr.setRequestHeader('Accept', 'application/json');
        if (payload !== undefined) {
          xhr.setRequestHeader('Content-Type', 'application/json');
        }
        if (token) {
          xhr.setRequestHeader('Authorization', 'Bearer ' + token);
        }
        xhr.onload = (): void => finish(undefined, { status: xhr.status, text: xhr.responseText });
        xhr.onerror = (): void => finish(new Error('Flow request failed. Check endpoint availability and authorized CORS settings.'));
        xhr.onabort = (): void => finish(new Error('Flow request was cancelled; completion is unknown.'));
        xhr.send(payload === undefined ? undefined : JSON.stringify(payload));
      }).catch((): void => finish(new Error('Token acquisition or request setup failed. Sign in again and verify configuration.')));
    });
  }

  private async execute(context: IFlowContext): Promise<void> {
    const steps = this.getSteps(context.operation).map((step: IFlowStep): IFlowStep => ({ ...step }));
    if (!steps.length) {
      throw new Error('No enabled flows are configured for ' + context.operation + '.');
    }
    steps.forEach((step: IFlowStep): void => {
      this.validateEndpoint(step.endpoint, step.authentication);
    });
    this._busy = true;
    if (this._runButton) {
      this._runButton.disabled = true;
    }
    if (this._signInButton) {
      this._signInButton.disabled = true;
    }
    this.logDiagnostic('Running ' + String(steps.length) + ' ordered flows for operation ' + context.operation + '.');
    try {
      await runSequence(steps, context, {
        request: (step: IFlowStep, payload: any): Promise<IFlowResponse> =>
          this.request(step.endpoint, step.authentication, step.timeoutMs, payload),
        progress: (name: string, index: number, count: number): void =>
          this.setStatus(String(index) + '/' + String(count) + ': ' + name + '. ' + strings.KeepOpen)
      });
      this.setStatus('Completed ' + String(steps.length) + ' flows in order.');
    } finally {
      this._busy = false;
      if (this._runButton && !this._disposed) {
        this._runButton.disabled = false;
      }
      if (this._signInButton && !this._disposed) {
        this._signInButton.disabled = !this._msal;
      }
    }
  }

  private collectInputs(operation: string): { [stepId: string]: { [name: string]: any } } {
    const result = createDictionary<{ [name: string]: any }>();
    this.getSteps(operation).forEach((step: IFlowStep): void => {
      result[step.id] = createDictionary<any>();
      const schema = step.schemaJson ? JSON.parse(step.schemaJson) : {};
      const properties = schema.properties || {};
      Object.keys(properties).forEach((name: string): void => {
        const text = (this._inputs[step.id] || {})[name];
        if (text === undefined) {
          return;
        }
        const field = properties[name] || {};
        if (text === '' && (schema.required || []).indexOf(name) < 0) {
          return;
        }
        let value: any = text;
        if (field.type === 'number' || field.type === 'integer') {
          if (text.trim() === '' || !isFinite(Number(text))) {
            throw new Error(step.name + ': ' + name + ' requires a number.');
          }
          value = Number(text);
        } else if (field.type === 'boolean') {
          value = text === 'true';
        } else if (field.type === 'object' || field.type === 'array') {
          value = JSON.parse(text);
        }
        result[step.id][name] = value;
      });
    });
    return result;
  }

  private runManual(): void {
    if (this._busy) {
      return;
    }
    const operation = this.properties.manualOperation || 'manual';
    try {
      const context: IFlowContext = {
        operation: operation, siteUrl: this.context.pageContext.web.absoluteUrl,
        listName: this.properties.manualListName || '', itemId: Number(this.properties.manualItemId || 0),
        sourceControl: 'FlowControl', sourceInstanceId: this.context.instanceId, values: {},
        inputs: this.collectInputs(operation)
      };
      this._queue.enqueue('manual-' + String(++this._manualCounter), context).catch((error: Error): void =>
        this.setStatus(error.message, true));
    } catch (error) {
      const message = error && error.message ? error.message : 'Manual flow inputs are invalid.';
      this.setStatus(message, true);
      console.error('[FlowControlWebPart] ' + message);
    }
  }

  private async loadCatalog(): Promise<void> {
    if (!this.properties.discoveryUrl) {
      this.setStatus('Configure a same-origin protected discovery API. No API is deployed by this web part.', true);
      return;
    }
    this.setStatus('Loading approved flows...');
    try {
      const response = await this.request(this.properties.discoveryUrl, 'windows', 30000);
      if (response.status !== 200) {
        throw new Error('Flow discovery returned HTTP ' + String(response.status) + '.');
      }
      const body = JSON.parse(response.text);
      if (!body || !Array.isArray(body.flows)) {
        throw new Error('The discovery API must return { flows: [...] }.');
      }
      const flows: ICatalogFlow[] = body.flows;
      const ids: string[] = [];
      flows.forEach((flow: ICatalogFlow): void => {
        if (!flow || typeof flow.id !== 'string' || !flow.id || ids.indexOf(flow.id) >= 0
          || typeof flow.displayName !== 'string' || !flow.schema || flow.schema.type !== 'object'
          || ['signedUrl', 'windows', 'entra'].indexOf(flow.authentication) < 0) {
          throw new Error('The discovery API returned an invalid or duplicate approved flow definition.');
        }
        this.validateEndpoint(flow.endpoint, flow.authentication);
        validateSchemaDefinition(flow.schema);
        ids.push(flow.id);
      });
      this._catalog = flows;
      this.setStatus('Loaded ' + String(flows.length) + ' approved HTTP-triggered flows.');
      this.context.propertyPane.refresh();
    } catch (error) {
      this._catalog = [];
      const message = error && error.message ? error.message : 'Flow discovery failed.';
      this.setStatus(message, true);
      console.error('[FlowControlWebPart] ' + message);
    }
  }

  protected onThemeChanged(theme: any): void {
    this._theme = theme;
    if (this._rendered && !this._disposed) {
      this.render();
    }
  }

  private appearance(value: string, semantic: string, palette: string, fallback: string): string {
    const mode = this.properties.appearanceMode;
    if (mode !== 'siteTheme' && (mode !== 'siteThemeOverrides' || value)) {
      return value || fallback;
    }
    const theme = this._theme || {};
    return String(theme.semanticColors && theme.semanticColors[semantic] || theme.palette && theme.palette[palette] || fallback);
  }

  private commandButton(label: string, icon: string, action: () => void): HTMLButtonElement {
    const button = document.createElement('button');
    button.type = 'button';
    button.className = 'gc-command-button';
    button.title = label;
    button.setAttribute('aria-label', label);
    const mode = this.properties.buttonDisplayMode || 'text';
    if (mode === 'text') {
      button.textContent = label;
    } else {
      const content = document.createElement('span');
      content.className = 'gc-command-content';
      const iconElement = document.createElement('i');
      iconElement.className = 'ms-Icon ms-Icon--' + icon;
      iconElement.setAttribute('aria-hidden', 'true');
      const text = document.createElement('span');
      text.textContent = label;
      if (mode === 'icon') {
        text.className = 'gc-visually-hidden';
        button.className += ' gc-command-button-icon-only';
      }
      content.appendChild(iconElement);
      content.appendChild(text);
      button.appendChild(content);
    }
    button.onclick = action;
    return button;
  }

  private renderInputs(root: HTMLElement): void {
    this.getSteps(this.properties.manualOperation || 'manual').forEach((step: IFlowStep): void => {
      if (!step.schemaJson) {
        return;
      }
      const schema = JSON.parse(step.schemaJson);
      validateSchemaDefinition(schema);
      const group = document.createElement('fieldset');
      const legend = document.createElement('legend');
      legend.textContent = step.name + ' parameters';
      group.appendChild(legend);
      if (!this._inputs[step.id]) {
        this._inputs[step.id] = createDictionary<string>();
      }
      Object.keys(schema.properties || {}).forEach((name: string): void => {
        const field = schema.properties[name];
        const required = (schema.required || []).indexOf(name) >= 0;
        const label = document.createElement('label');
        label.textContent = String(field.title || name) + (required ? ' *' : '');
        label.style.display = 'block';
        let input: HTMLInputElement | HTMLTextAreaElement | HTMLSelectElement;
        if (field.type === 'boolean' || Array.isArray(field.enum)) {
          const select = document.createElement('select');
          const values = field.type === 'boolean' ? ['false', 'true'] : field.enum.map(String);
          values.forEach((value: string): void => {
            const option = document.createElement('option');
            option.value = value;
            option.textContent = value;
            select.appendChild(option);
          });
          input = select;
        } else if (field.type === 'object' || field.type === 'array') {
          input = document.createElement('textarea');
        } else {
          const text = document.createElement('input');
          text.type = field.type === 'number' || field.type === 'integer' ? 'number' : 'text';
          input = text;
        }
        if (this._inputs[step.id][name] === undefined) {
          this._inputs[step.id][name] = field.default === undefined
            ? (field.type === 'boolean' ? 'false' : '') : (typeof field.default === 'object' ? JSON.stringify(field.default) : String(field.default));
        }
        input.value = this._inputs[step.id][name];
        input.setAttribute('aria-label', String(field.title || name));
        input.style.width = '100%';
        input.onchange = (): void => { this._inputs[step.id][name] = input.value; };
        label.appendChild(input);
        group.appendChild(label);
      });
      root.appendChild(group);
    });
  }

  public render(): void {
    applyOverrideCss(this.properties.overrideCssUrl || '', this.context.instanceId);
    this.domElement.innerHTML = '';
    this.domElement.setAttribute('data-spse-instance-id', this.context.instanceId);
    this.domElement.setAttribute('data-spse-control-title', this.title || '');
    this.domElement.setAttribute('data-spse-exclude-from-tabs', String(this.properties.excludeFromTabs === true));
    const style = document.createElement('style');
    style.textContent = '.spse-flow-control .gc-command-content{display:inline-flex;align-items:center;gap:8px}.spse-flow-control .gc-command-button-icon-only{min-width:32px}.spse-flow-control .gc-visually-hidden{position:absolute;width:1px;height:1px;padding:0;margin:-1px;overflow:hidden;clip:rect(0,0,0,0);white-space:nowrap;border:0}.spse-flow-control .gc-compact-icon-button{padding:4px}.spse-flow-control .spse-flow-controls{display:flex;gap:8px;width:100%}.spse-flow-control fieldset{margin:8px 0;border:1px solid #ccc}.spse-flow-control button:disabled{opacity:.6;cursor:wait!important}';
    this.domElement.appendChild(style);
    const root = document.createElement('div');
    root.className = 'spse-flow-control';
    const row = document.createElement('div');
    row.className = 'spse-flow-controls';
    row.style.justifyContent = this.properties.alignment === 'left' ? 'flex-start'
      : this.properties.alignment === 'center' ? 'center' : 'flex-end';
    this._runButton = this.commandButton(this.properties.buttonLabel || strings.Run, 'Flow', (): void => this.runManual());
    const background = this.appearance(this.properties.buttonBackgroundColor, 'primaryButtonBackground', 'themePrimary', '#f0f0f0');
    this._runButton.style.backgroundColor = background;
    this._runButton.style.color = this.appearance(this.properties.buttonTextColor, 'primaryButtonText', 'white', '#000000');
    this._runButton.style.borderColor = this.appearance(this.properties.buttonBorderColor, 'primaryButtonBorder', 'themePrimary', background);
    this._runButton.style.borderStyle = 'solid';
    this._runButton.style.borderWidth = String(this.properties.buttonBorderWidth === undefined ? 1 : this.properties.buttonBorderWidth) + 'px';
    this._runButton.style.borderRadius = this.properties.buttonCornerStyle === 'rounded'
      ? String(this.properties.buttonCornerRadius === undefined ? 4 : this.properties.buttonCornerRadius) + 'px' : '0';
    const themeFont = this._theme && this._theme.fonts && this._theme.fonts.medium && this._theme.fonts.medium.fontFamily || 'inherit';
    this._runButton.style.fontFamily = this.properties.appearanceMode === 'siteTheme'
      ? themeFont : this.properties.buttonFontFamily || (this.properties.appearanceMode === 'siteThemeOverrides' ? themeFont : 'inherit');
    this._runButton.style.fontSize = String(this.properties.buttonFontSize || 14) + 'px';
    this._runButton.style.fontStyle = this.properties.buttonFontStyle || 'normal';
    this._runButton.style.fontWeight = this.properties.buttonFontBold ? 'bold' : 'normal';
    this._runButton.style.padding = '8px 18px';
    this._runButton.style.cursor = 'pointer';
    this._runButton.disabled = this._busy;
    row.appendChild(this._runButton);
    if ((this.properties.steps || []).some((step: IFlowStep): boolean => step.enabled !== false && step.authentication === 'entra')) {
      this._signInButton = this.commandButton(strings.SignIn, 'Signin', (): void => this.signIn());
      this._signInButton.disabled = !this._msal || this._busy;
      row.appendChild(this._signInButton);
    }
    root.appendChild(row);
    this._status = document.createElement('div');
    this._status.setAttribute('aria-live', 'polite');
    root.appendChild(this._status);
    this.domElement.appendChild(root);
    this.setStatus(this._message || strings.KeepOpen, this._error);
    try {
      this.renderInputs(root);
    } catch (error) {
      this._runButton.disabled = true;
      this.setStatus('Flow parameter schema is invalid: ' + String(error && error.message || error), true);
      console.error('[FlowControlWebPart] Invalid parameter schema.');
    }
    this._rendered = true;
  }

  private flowCollectionField(): IPropertyPaneField<IPropertyPaneCustomFieldProps> {
    return {
      type: PropertyPaneFieldType.Custom, targetProperty: 'steps',
      properties: {
        key: 'flow-collection',
        onRender: (element: HTMLElement, context?: any, changeCallback?: (targetProperty?: string, newValue?: any) => void): void => {
          element.innerHTML = '';
          element.className = 'spse-flow-control';
          const notify = (refresh: boolean): void => {
            const rows = (this.properties.steps || []).slice();
            if (changeCallback) {
              changeCallback('steps', rows);
            } else {
              this.properties.steps = rows;
            }
            if (refresh) {
              this.context.propertyPane.refresh();
            }
            this.render();
          };
          const discover = this.commandButton('Load approved flows', 'Search', (): void => { this.loadCatalog(); });
          element.appendChild(discover);
          (this.properties.steps || []).forEach((step: IFlowStep, index: number): void => {
            const group = document.createElement('fieldset');
            const legend = document.createElement('legend');
            legend.textContent = String(index + 1) + '. ' + step.name;
            group.appendChild(legend);
            const textField = (labelText: string, value: string, change: (value: string) => void, multiline: boolean = false): void => {
              const label = document.createElement('label');
              label.textContent = labelText;
              label.style.display = 'block';
              const input = multiline ? document.createElement('textarea') : document.createElement('input');
              input.value = value || '';
              input.style.width = '100%';
              input.setAttribute('aria-label', labelText);
              input.onchange = (): void => { change(input.value); notify(false); };
              label.appendChild(input);
              group.appendChild(label);
            };
            const selectField = (labelText: string, value: string, options: string[], change: (value: string) => void): void => {
              const label = document.createElement('label');
              label.textContent = labelText;
              label.style.display = 'block';
              const select = document.createElement('select');
              select.setAttribute('aria-label', labelText);
              options.forEach((optionText: string): void => {
                const option = document.createElement('option');
                option.textContent = optionText;
                option.value = optionText;
                select.appendChild(option);
              });
              select.value = value;
              select.onchange = (): void => { change(select.value); notify(false); };
              label.appendChild(select);
              group.appendChild(label);
            };
            textField('Name', step.name, (value: string): void => { step.name = value; });
            selectField('Operation', step.operation, ['manual', 'add', 'update', 'delete'], (value: string): void => { step.operation = value; });
            selectField('Enabled', step.enabled === false ? 'No' : 'Yes', ['Yes', 'No'], (value: string): void => { step.enabled = value === 'Yes'; });
            textField('Endpoint', step.endpoint, (value: string): void => { step.endpoint = value; });
            selectField('Authentication', step.authentication, ['signedUrl', 'windows', 'entra'], (value: string): void => { step.authentication = value; });
            textField('Timeout seconds (1-120)', String(step.timeoutMs / 1000), (value: string): void => { step.timeoutMs = Number(value) * 1000; });
            textField('Payload JSON / placeholders', step.payloadJson, (value: string): void => { step.payloadJson = value; }, true);
            textField('Parameter schema JSON (optional)', step.schemaJson || '', (value: string): void => {
              step.schemaJson = value;
              delete this._inputs[step.id];
            }, true);
            if (this._catalog.length) {
              const select = document.createElement('select');
              select.setAttribute('aria-label', 'Choose approved flow');
              const empty = document.createElement('option');
              empty.textContent = 'Choose approved flow';
              empty.value = '';
              select.appendChild(empty);
              this._catalog.forEach((flow: ICatalogFlow): void => {
                const option = document.createElement('option');
                option.value = flow.id;
                option.textContent = flow.displayName;
                select.appendChild(option);
              });
              select.onchange = (): void => {
                const flow = this._catalog.filter((item: ICatalogFlow): boolean => item.id === select.value)[0];
                if (flow) {
                  step.name = flow.displayName;
                  step.endpoint = flow.endpoint;
                  step.authentication = flow.authentication;
                  step.schemaJson = JSON.stringify(flow.schema);
                  step.payloadJson = '"{{inputs}}"';
                  delete this._inputs[step.id];
                  notify(true);
                }
              };
              group.appendChild(select);
            }
            const move = (delta: number): void => {
              const rows = this.properties.steps;
              const destination = index + delta;
              if (destination >= 0 && destination < rows.length) {
                rows.splice(index, 1);
                rows.splice(destination, 0, step);
                notify(true);
              }
            };
            group.appendChild(this.commandButton('Move up', 'Up', (): void => move(-1)));
            group.appendChild(this.commandButton('Move down', 'Down', (): void => move(1)));
            group.appendChild(this.commandButton('Remove flow', 'Delete', (): void => {
              this.properties.steps.splice(index, 1);
              delete this._inputs[step.id];
              notify(true);
            }));
            element.appendChild(group);
          });
          element.appendChild(this.commandButton('Add flow', 'Add', (): void => {
            if (!this.properties.steps) {
              this.properties.steps = [];
            }
            this.properties.steps.push({
              id: this.context.instanceId + '-' + String(Date.now()) + '-' + String(++this._manualCounter),
              name: 'New flow', operation: this.properties.manualOperation || 'manual', enabled: true,
              endpoint: '', authentication: 'windows', timeoutMs: 120000,
              payloadJson: '{"siteUrl":"{{siteUrl}}","listName":"{{listName}}","itemId":"{{itemId}}","operation":"{{operation}}"}'
            });
            notify(true);
          }));
        }
      }
    };
  }

  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    if (['clientId', 'tenantId', 'cloud', 'redirectUri', 'msalBundleUrl'].indexOf(propertyPath) >= 0 && oldValue !== newValue) {
      this.prepareAuthentication();
    }
    if (propertyPath === 'appearanceMode' || propertyPath === 'buttonCornerStyle') {
      this.context.propertyPane.refresh();
    }
  }

  private getWebPartVersion(): string {
    return packageSolutionConfig.solution.version || this.context.manifest.version;
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const strictTheme = this.properties.appearanceMode === 'siteTheme';
    return {
      pages: [{
        header: { description: '' },
        groups: [
          { groupName: 'Version: ' + this.getWebPartVersion(), groupFields: [PropertyPaneLabel('propertyPaneVersionInfo', { text: ' ' })] },
          { groupName: 'Flow collections', groupFields: [this.flowCollectionField()] },
          {
            groupName: 'Manual and operation triggers',
            groupFields: [
              PropertyPaneDropdown('manualOperation', { label: 'Manual button collection', options: ['manual', 'add', 'update', 'delete'].map((key: string) => ({ key: key, text: key })) }),
              PropertyPaneTextField('manualListName', { label: 'Manual context list name' }),
              PropertyPaneTextField('manualItemId', { label: 'Manual context item ID' }),
              PropertyPaneCheckbox('enableEventTriggers', { text: 'Run after completed item operations' }),
              PropertyPaneTextField('eventSources', { label: 'Source controls (comma separated)' }),
              PropertyPaneTextField('eventSiteUrl', { label: 'Source site URL (blank = this web)' }),
              PropertyPaneTextField('eventListName', { label: 'Source list name (blank = all lists)' }),
              PropertyPaneTextField('eventInstanceId', { label: 'Source instance ID (blank = all matching instances)' })
            ]
          },
          {
            groupName: 'Authentication and discovery',
            groupFields: [
              PropertyPaneTextField('discoveryUrl', { label: 'Same-origin protected discovery API URL' }),
              PropertyPaneTextField('allowedEndpointOrigins', { label: 'Allowed direct flow origins (one per line)', multiline: true }),
              PropertyPaneCheckbox('signedUrlAcknowledged', { text: 'I accept that signed URLs are visible and reusable; low-risk workflows only' }),
              PropertyPaneDropdown('cloud', { label: 'Entra cloud', options: ['Commercial', 'GCC', 'GCC High', 'DoD'].map((key: string) => ({ key: key, text: key })) }),
              PropertyPaneTextField('tenantId', { label: 'Entra tenant ID (not a secret)' }),
              PropertyPaneTextField('clientId', { label: 'Entra public-client application ID (not a secret)' }),
              PropertyPaneTextField('redirectUri', { label: 'Approved same-origin SPA redirect URI' }),
              PropertyPaneTextField('msalBundleUrl', { label: 'Approved same-origin browser-ready MSAL bundle URL' })
            ]
          },
          {
            groupName: 'Button appearance',
            groupFields: [
              PropertyPaneDropdown('appearanceMode', { label: 'Appearance mode', options: [
                { key: 'manual', text: 'Manual styling' }, { key: 'siteTheme', text: 'Site theme only' },
                { key: 'siteThemeOverrides', text: 'Site theme with overrides' }
              ] }),
              PropertyPaneTextField('buttonLabel', { label: 'Button label' }),
              PropertyPaneDropdown('buttonDisplayMode', { label: 'Button display', options: [
                { key: 'text', text: 'Text' }, { key: 'iconText', text: 'Icon and text' }, { key: 'icon', text: 'Icon only' }
              ] }),
              PropertyPaneDropdown('alignment', { label: 'Alignment', options: ['left', 'center', 'right'].map((key: string) => ({ key: key, text: key })) }),
              PropertyFieldColorPicker('buttonTextColor', { label: 'Text color', selectedColor: this.properties.buttonTextColor || '#000000', onPropertyChange: this.onPropertyPaneFieldChanged, properties: this.properties, alphaSliderHidden: true, style: PropertyFieldColorPickerStyle.Inline, key: 'flow-text-color', disabled: strictTheme }),
              PropertyFieldColorPicker('buttonBackgroundColor', { label: 'Background color', selectedColor: this.properties.buttonBackgroundColor || '#f0f0f0', onPropertyChange: this.onPropertyPaneFieldChanged, properties: this.properties, alphaSliderHidden: true, style: PropertyFieldColorPickerStyle.Inline, key: 'flow-background-color', disabled: strictTheme }),
              PropertyFieldColorPicker('buttonBorderColor', { label: 'Border color', selectedColor: this.properties.buttonBorderColor || '#f0f0f0', onPropertyChange: this.onPropertyPaneFieldChanged, properties: this.properties, alphaSliderHidden: true, style: PropertyFieldColorPickerStyle.Inline, key: 'flow-border-color', disabled: strictTheme }),
              PropertyPaneSlider('buttonBorderWidth', { label: 'Border width', min: 0, max: 10 }),
              PropertyPaneTextField('buttonFontFamily', { label: 'Font family', disabled: strictTheme }),
              PropertyPaneSlider('buttonFontSize', { label: 'Font size', min: 10, max: 48 }),
              PropertyPaneDropdown('buttonFontStyle', { label: 'Font style', options: ['normal', 'italic', 'oblique', 'initial', 'inherit', 'unset'].map((key: string) => ({ key: key, text: key })) }),
              PropertyPaneCheckbox('buttonFontBold', { text: 'Bold font' }),
              PropertyPaneDropdown('buttonCornerStyle', { label: 'Corners', options: [{ key: 'square', text: 'Square' }, { key: 'rounded', text: 'Rounded' }] }),
              PropertyPaneSlider('buttonCornerRadius', { label: 'Corner radius', min: 0, max: 40 }),
              PropertyPaneTextField('overrideCssUrl', { label: 'Override CSS URL' })
            ]
          },
          {
            groupName: 'Diagnostics',
            groupFields: [
              PropertyPaneCheckbox('enableDiagnostics', { text: 'Enable diagnostics', checked: this.properties.enableDiagnostics !== false }),
              PropertyPaneCheckbox('excludeFromTabs', { text: 'Exclude this control from tabs' })
            ]
          }
        ]
      }]
    };
  }

  protected onDispose(): void {
    this._disposed = true;
    this._authGeneration++;
    this._queue.close();
    window.removeEventListener(EVENT_NAME, this._operationHandler);
    window.removeEventListener('beforeunload', this._beforeUnloadHandler);
    this._cancelRequests.slice().forEach((cancel: () => void): void => cancel());
    this._msal = undefined;
    this._account = undefined;
    const override = document.getElementById('spse-flow-override-css-' + this.context.instanceId);
    if (override && override.parentNode) {
      override.parentNode.removeChild(override);
    }
    this.domElement.innerHTML = '';
  }
}
