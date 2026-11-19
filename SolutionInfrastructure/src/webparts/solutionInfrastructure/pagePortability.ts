import { sha256 } from 'js-sha256';
import { PageRegistration, SolutionDefinition, ResourceDefinition, Binding, resourceTitle, suggestedResourceUrl } from './engine';
import { ControlVersionFinding } from './pageControlVersions';

export interface PageControl { id: string; title: string; dataVersion: string; pages: string[]; available: boolean; verification: 'Available' | 'Missing' | 'Unverified'; version: string; }
export interface AvailablePageControl { id: string; title: string; version: string; }
export interface NativePageState { PageLayoutType?: string; PromotedState?: number; }
export interface PageDestination {
  id: string; url: string; exists: boolean; etag: string; action: string;
  values: { [name: string]: Object | string | number | boolean };
  native?: NativePageState;
  setupFingerprint?: string;
  reuseReservation?: boolean;
}
export interface PageDeploymentPlan {
  controlVersions?: ControlVersionFinding[];
  targetScope?: string;
  target: string; solution: SolutionDefinition; controls: PageControl[]; pages: PageDestination[];
  blockers: string[]; warnings: string[]; fingerprint: string;
}
export interface PageWebPartData {
  id: string; instanceId?: string; title?: string; dataVersion?: string; properties?: Object; serverProcessedContent?: Object;
  componentType?: string; extensionType?: string;
}
export interface PageMarkup {
  controls: PageWebPartData[]; references: string[]; issues: string[];
  canvas: string; layout: string; excludedComponentIds: string[];
}
export const portablePageFields: string[] = ['Title', 'Description', 'BannerImageUrl', 'BannerImageOffset', 'PageLayoutType', 'TopicHeader', 'AlternativeText', 'PromotedState'];

export interface PageReference {
  title: string; configured: string; resourceId: string; scope: string;
  path: string; value: string; evidence: { path: string; value: string }[];
  status: 'Confirmed' | 'NameMatch' | 'External' | 'Unresolved' | 'Ambiguous';
}
export interface PageInstanceInventory extends PageWebPartData { references: PageReference[]; issues: string[]; }
export function pageInventory(page: PageRegistration, solution: SolutionDefinition): PageInstanceInventory[] {
  const markup = pageMarkup(page.canvas);
  return markup.controls.map(control => {
    const result: PageInstanceInventory = { ...control, references: [], issues: markup.issues.slice() };
    const sourceWeb = page.sourceWeb.replace(/\/$/, '').toLowerCase();
    const inspect = (value: Object | string, path: string, depth: number, scope: string): void => {
      if (depth > 16) { result.issues.push('Configuration nesting exceeds the supported inventory depth.'); return; }
      if (typeof value === 'string') {
        if (/^\s*[\[{]/.test(value)) {
          try { inspect(JSON.parse(value), path, depth + 1, scope); } catch (error) { result.issues.push('Serialized configuration could not be inspected at ' + path + ': ' + error.message); }
          return;
        }
        const nameReference = /(?:^|\.)(?:\w*list|\w*library)(?:name|title)$/i.test(path);
        const explicitReference = /(?:^|\.)(?:\w*list|\w*library)(?:id|guid|url|name|title)?$/i.test(path);
        const guidMatches = value.match(/[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}/ig) || [];
        const viewReference = /(?:^|\.)(?:\w*view)(?:id|guid)$/i.test(path) && guidMatches.length > 0;
        const urlReference = /^(?:https?:\/\/|\/(?!\/))/i.test(value);
        let external = !!scope && scope !== sourceWeb;
        if (urlReference) {
          try {
            const reference = new URL(value, page.sourceWeb);
            const source = new URL(page.sourceWeb);
            external = external || reference.origin !== source.origin || decodeURIComponent(reference.pathname).toLowerCase()
              .indexOf(decodeURIComponent(source.pathname).replace(/\/$/, '').toLowerCase() + '/') !== 0;
          } catch (error) { result.issues.push('Reference URL could not be inspected at ' + path + ': ' + error.message); }
        }
        const add = (resource: ResourceDefinition, status: PageReference['status']): void => {
          const configured = nameReference || !resource ? value : resource.name;
          const resourceId = resource ? resource.id : '';
          const previous = result.references.filter(reference => reference.scope === scope && (resourceId ?
            reference.resourceId === resourceId : !reference.resourceId && reference.value.toLowerCase() === value.toLowerCase()))[0];
          if (previous) {
            previous.evidence.push({ path, value });
            if (status === 'Confirmed') { previous.status = status; }
            return;
          }
          result.references.push({ title: resource ? resourceTitle(solution, resource) : '', configured, resourceId, scope, path, value,
            evidence: [{ path, value }], status });
        };
        let recognized = false;
        (page.snapshot && page.snapshot.resources || []).forEach(source => {
          const resource = solution.resources.filter(candidate => candidate.id === source.resourceId)[0];
          if (!resource) { return; }
          const ids = [source.listId].concat(Object.keys(source.views).map(key => source.views[key]));
          const matchedId = guidMatches.some(guid => ids.some(id => guid.toLowerCase() === id.toLowerCase()));
          let matchedUrl = false;
          if (urlReference) {
            try {
              const reference = new URL(value, page.sourceWeb);
              const sourceUrl = new URL(source.url, page.sourceWeb);
              matchedUrl = reference.origin === sourceUrl.origin && (decodeURIComponent(reference.pathname).toLowerCase() === decodeURIComponent(sourceUrl.pathname).toLowerCase() ||
                decodeURIComponent(reference.pathname).toLowerCase().indexOf(decodeURIComponent(sourceUrl.pathname).replace(/\/$/, '').toLowerCase() + '/') === 0);
            } catch (error) { result.issues.push('Reference URL could not be inspected at ' + path + ': ' + error.message); }
          }
          if (matchedId || matchedUrl) {
            recognized = true; add(external || !scope ? undefined : resource, external ? 'External' : scope ? 'Confirmed' : 'Unresolved');
          }
        });
        if (!recognized && nameReference && scope === sourceWeb) {
          const titleMatches = solution.resources.filter(resource => resourceTitle(solution, resource).toLowerCase() === value.trim().toLowerCase());
          const matches = titleMatches.length ? titleMatches : solution.resources.filter(resource => resource.name.toLowerCase() === value.trim().toLowerCase());
          if (matches.length) {
            recognized = true; add(matches.length === 1 ? matches[0] : undefined, matches.length === 1 ? 'NameMatch' : 'Ambiguous');
          }
        }
        if (!recognized && value && (explicitReference || viewReference)) {
          add(undefined, external ? 'External' : 'Unresolved');
        }
      } else if (value && typeof value === 'object') {
        const object = value as { [key: string]: Object | string };
        let currentScope = scope;
        const scopes: string[] = [];
        Object.keys(object).filter(key => /^(?:webUrl|siteUrl|targetWebUrl|sourceWebUrl)$/i.test(key)).forEach(key => {
          if (!object[key]) { return; }
          try {
            if (typeof object[key] !== 'string') { throw new Error('Configured web URL must be text.'); }
            const web = new URL(object[key] as string, page.sourceWeb.replace(/\/$/, '') + '/');
            if (!/^https?:$/.test(web.protocol) || web.search || web.hash || web.username || web.password) { throw new Error('Configured web URL is not a plain HTTP(S) web address.'); }
            const url = web.href.replace(/\/$/, '').toLowerCase();
            if (scopes.indexOf(url) < 0) { scopes.push(url); }
          } catch (error) { scopes.push(''); result.issues.push('Cannot determine list web at ' + path + '.' + key + ': ' + error.message); }
        });
        if (scopes.length) {
          currentScope = scopes.length === 1 ? scopes[0] : '';
          if (scopes.length > 1) { result.issues.push('Conflicting web URLs prevent reliable list-name matching at ' + path + '.'); }
        }
        Object.keys(object).forEach(key => inspect(object[key], path + '.' + key, depth + 1, currentScope));
      }
    };
    inspect(control.properties, 'properties', 0, sourceWeb); inspect(control.serverProcessedContent, 'serverProcessedContent', 0, sourceWeb);
    return result;
  });
}

export function pageMarkup(canvas: string, layout: string = ''): PageMarkup {
  const result: PageMarkup = { controls: [], references: [], issues: [], canvas, layout, excludedComponentIds: [] };
  const excluded = (data: PageWebPartData): boolean => {
    // SharePoint can persist its Title Area in CanvasContent1, not only LayoutWebpartsContent.
    const exclude = data.id.toLowerCase() === 'cbe7b0a9-3504-44dd-a3a3-0e5cacd07788' ||
      data.componentType === 'Extension' || data.extensionType === 'ApplicationCustomizer';
    if (exclude && result.excludedComponentIds.indexOf(data.id.toLowerCase()) < 0) { result.excludedComponentIds.push(data.id.toLowerCase()); }
    return exclude;
  };
  const retain = (markup: string, index: number): void => {
    if (index === 0) { result.canvas = markup; } else { result.layout = markup; }
    if (/<script[\s>]|<[^>]+\son[a-z]+\s*=|(?:javascript|vbscript)\s*:|srcdoc\s*=/i.test(markup)) {
      result.issues.push('Page markup contains active script or event-handler HTML and cannot be deployed.');
    }
  };
  const references = (value: Object | string, depth: number = 0): void => {
    if (depth > 16) { result.issues.push('Nested page configuration exceeds the supported inspection depth.'); return; }
    if (typeof value === 'string') {
      if (/^\s*[\[{]\s*["{[]/.test(value)) {
        try { references(JSON.parse(value), depth + 1); } catch (error) {
          result.issues.push('Serialized page configuration could not be inspected: ' + error.message);
        }
      }
      const matches = value.match(/(?:https?:\/\/|\/)[^\s"'<>\\{}()[\]]+/g) || [];
      matches.forEach(url => { if (result.references.indexOf(url) < 0) { result.references.push(url); } });
    } else if (value && typeof value === 'object') {
      Object.keys(value).forEach(key => references((value as { [name: string]: Object | string })[key], depth + 1));
    }
  };
  [canvas, layout].forEach((markup, markupIndex) => {
    if (!markup) { return; }
    if (/^\s*[\[{]/.test(markup)) {
      const descriptors: PageWebPartData[] = JSON.parse(markup);
      if (!Array.isArray(descriptors) || descriptors.some(data => !data || !/^[a-f0-9-]{36}$/i.test(data.id))) {
        throw new Error('Unsupported page layout descriptors.');
      }
      const content = descriptors.filter(data => !excluded(data));
      retain(content.length === descriptors.length ? markup : content.length ? JSON.stringify(content) : '', markupIndex);
      result.controls.push(...content);
      content.forEach(data => { references(data.properties); references(data.serverProcessedContent); });
      return;
    }
    const document = new DOMParser().parseFromString('<html><body>' + markup + '</body></html>', 'text/html');
    const body = document.getElementsByTagName('body')[0];
    const elements = document.getElementsByTagName('*');
    const removed: Element[] = [];
    for (let index = 0; index < elements.length; index++) {
      const element = elements[index];
      const descriptor = element.getAttribute('data-sp-webpartdata');
      if (descriptor) {
        const data: PageWebPartData = JSON.parse(descriptor);
        if (!data || !/^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i.test(data.id)) {
          throw new Error('Page contains an invalid web-part descriptor.');
        }
        if (excluded(data)) {
          let boundary = element;
          let parent = element.parentNode;
          while (parent && parent !== body) {
            if (parent.nodeType === 1 && (parent as Element).hasAttribute('data-sp-canvascontrol')) { boundary = parent as Element; break; }
            parent = parent.parentNode;
          }
          removed.push(boundary);
        }
      }
    }
    removed.forEach(element => { if (element.parentNode) { element.parentNode.removeChild(element); } });
    const normalized = removed.length ? body.childNodes.length ?
      new XMLSerializer().serializeToString(body).replace(/^<body\b[^>]*>|<\/body>$/g, '') : '' : markup;
    retain(normalized, markupIndex);
    const retained = document.getElementsByTagName('*');
    for (let index = 0; index < retained.length; index++) {
      const element = retained[index];
      const descriptor = element.getAttribute('data-sp-webpartdata');
      if (descriptor) {
        const data: PageWebPartData = JSON.parse(descriptor);
        result.controls.push(data);
        references(data.properties); references(data.serverProcessedContent);
      }
      ['src', 'href', 'data-sp-src', 'data-sp-href', 'style'].forEach(name => {
        const value = element.getAttribute(name);
        if (value) { references(value); }
      });
    }
  });
  return result;
}

interface CatalogEnvelope {
  d?: Object; results?: Object; value?: Object; GetClientSideWebParts?: Object;
  __next?: string; 'odata.nextLink'?: string; '@odata.nextLink'?: string;
}
function catalogValueType(value: Object | string): string {
  return value === undefined ? 'missing' : typeof value === 'object' && !value ? 'null' : Array.isArray(value) ? 'array' : typeof value;
}
function normalizeCatalogGuid(value: string): string {
  if (typeof value !== 'string') { return undefined; }
  const id = value.charAt(0) === '{' && value.charAt(value.length - 1) === '}' ? value.slice(1, -1) : value;
  return /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i.test(id) ? id.toLowerCase() : undefined;
}
function catalogIdentifier(value: string): string {
  return normalizeCatalogGuid(value) ? ' (Id ' + value + ')' : '';
}
export function pageCatalog(response: Object | string): AvailablePageControl[] {
  let value = response;
  for (let depth = 0; depth < 5 && !Array.isArray(value); depth++) {
    if (typeof value === 'string') {
      try { value = JSON.parse(value); } catch (error) { throw new Error('The web-part catalog method result is not valid JSON.'); }
      continue;
    }
    if (!value || typeof value !== 'object') { throw new Error('SharePoint returned an unsupported web-part catalog response.'); }
    const envelope = value as CatalogEnvelope;
    if (envelope.__next || envelope['odata.nextLink'] || envelope['@odata.nextLink']) {
      throw new Error('The web-part catalog is incomplete; a continuation response cannot verify destination controls.');
    }
    const names = ['d', 'results', 'value', 'GetClientSideWebParts'].filter(name => Object.prototype.hasOwnProperty.call(envelope, name));
    if (names.length !== 1) { throw new Error('SharePoint returned an unsupported web-part catalog response.'); }
    value = (envelope as { [name: string]: Object })[names[0]];
  }
  if (!Array.isArray(value)) { throw new Error('SharePoint returned an unsupported web-part catalog response.'); }
  const rows = value as { Id: string; Manifest: string }[];
  return rows.map((row, index) => {
    const fail = (reason: string): Error => new Error('SharePoint returned an unverifiable web-part catalog entry ' + (index + 1) +
      catalogIdentifier(row && row.Id) + ': ' + reason);
    if (!row || typeof row !== 'object' || Array.isArray(row)) {
      throw fail('Entry must be an object; received ' + catalogValueType(row) + '.');
    }
    if (typeof row.Id !== 'string') { throw fail('Id is ' + catalogValueType(row.Id) + '; expected a string.'); }
    const id = normalizeCatalogGuid(row.Id);
    if (!id) { throw fail('Id is not a valid GUID.'); }
    if (typeof row.Manifest !== 'string') { throw fail('Manifest is ' + catalogValueType(row.Manifest) + '; expected a JSON string.'); }
    let manifest: { id: string; version: string; alias?: string; preconfiguredEntries?: { title?: { default?: string } }[] };
    try { manifest = JSON.parse(row.Manifest); } catch (error) { throw fail('Manifest is not valid JSON.'); }
    if (!manifest || typeof manifest !== 'object' || Array.isArray(manifest)) {
      throw fail('Manifest must decode to an object; received ' + catalogValueType(manifest) + '.');
    }
    if (typeof manifest.id !== 'string' || !manifest.id) {
      throw fail('Manifest.id is ' + (manifest.id === '' ? 'an empty string' : catalogValueType(manifest.id)) + '; expected a nonempty string.');
    }
    const manifestId = normalizeCatalogGuid(manifest.id);
    if (!manifestId) { throw fail('Manifest.id is not a valid GUID.'); }
    if (manifestId !== id) {
      throw fail('Manifest.id' + catalogIdentifier(manifest.id) + ' does not match the catalog Id.');
    }
    if (typeof manifest.version !== 'string') { throw fail('Manifest.version is ' + catalogValueType(manifest.version) + '; expected a string.'); }
    const entry = manifest.preconfiguredEntries && manifest.preconfiguredEntries[0];
    return { id: manifestId, version: manifest.version, title: entry && entry.title && entry.title.default || manifest.alias || row.Id };
  });
}

export function pagePlatformAsset(url: URL, source: URL): boolean {
  return url.origin === source.origin && url.pathname.toLowerCase() === '/_layouts/15/images/sitepagethumbnail.png';
}

export function pageTarget(page: PageRegistration, target: string): string {
  const source = new URL(page.sourceWeb);
  const root = source.pathname.replace(/\/$/, '') + '/SitePages/';
  if (page.serverRelativeUrl.toLowerCase().indexOf(root.toLowerCase()) !== 0) { throw new Error('Page URL is outside its source SitePages library.'); }
  const relative = page.serverRelativeUrl.slice(root.length);
  if (!/^[A-Za-z0-9 _.-]+(?:\/[A-Za-z0-9 _.-]+)*\.aspx$/i.test(relative) || relative.split('/').some(part => part === '.' || part === '..')) {
    throw new Error('Page target requires a safe SitePages folder and .aspx filename.');
  }
  return new URL(target).pathname.replace(/\/$/, '') + '/SitePages/' + relative;
}

export function solutionAssetFolder(solution: SolutionDefinition, target: string): string {
  if (!/^[A-Za-z][A-Za-z0-9_-]{0,15}$/.test(solution.abbreviation) || ['prefix', 'suffix'].indexOf(solution.naming) < 0) {
    throw new Error('A valid solution abbreviation and Prefix/Suffix setting are required for its assets folder.');
  }
  return new URL(target).pathname.replace(/\/$/, '') + '/SiteAssets/' + suggestedResourceUrl(solution, { name: 'Assets', kind: 'library' });
}

export function pageAssetTarget(solution: SolutionDefinition, document: { sha256: string; name: string; assetFileName?: string }, target: string): string {
  const extension = document.name.slice(document.name.lastIndexOf('.') + 1).toLowerCase();
  return solutionAssetFolder(solution, target) + '/' + (document.assetFileName === undefined ? document.sha256 + '.' + extension : document.assetFileName);
}

export function pageValues(page: PageRegistration, solution: SolutionDefinition, bindings: Binding[], target: string,
  webId: string, siteId: string, issues: string[], verifiedReferences: { [path: string]: string } = {}): { [name: string]: Object | string | number | boolean } {
  if (!page.snapshot) { issues.push(page.title + ': legacy inventory snapshot; recapture this page before deployment.'); return {}; }
  const snapshot = page.snapshot;
  const replacements: { source: string; target: string }[] = [
    { source: snapshot.sourceWebId, target: webId }, { source: snapshot.sourceSiteId, target: siteId }
  ];
  const roots: string[] = [];
  snapshot.resources.forEach(resource => {
    const binding = bindings.filter(value => value.resourceId === resource.resourceId)[0];
    if (!binding) { issues.push(page.title + ': provision resource ' + resource.resourceId + ' before recreating pages.'); return; }
    replacements.push({ source: resource.listId, target: binding.listId });
    const destination = new URL(target).pathname.replace(/\/$/, '') + '/' + binding.url;
    replacements.push({ source: resource.url, target: destination });
    roots.push(resource.url.toLowerCase());
    Object.keys(resource.views).forEach(id => {
      if (!binding.views[id]) { issues.push(page.title + ': provision view ' + id + ' before recreating pages.'); } else {
        replacements.push({ source: resource.views[id], target: binding.views[id].id });
      }
    });
  });
  snapshot.assets.forEach(asset => {
    const document = (solution.documents || []).filter(value => value.id === asset.documentId)[0];
    if (!document) { issues.push(page.title + ': missing asset ' + asset.sourceUrl); return; }
    replacements.push({ source: asset.sourceUrl, target: pageAssetTarget(solution, document, target) });
  });
  solution.pages.forEach(value => replacements.push({ source: value.serverRelativeUrl, target: pageTarget(value, target) }));
  const source = new URL(page.sourceWeb);
  const sourceRoot = source.pathname.replace(/\/$/, '');
  const markup = pageMarkup(page.canvas, snapshot.layout);
  issues.push(...markup.issues.map(issue => page.title + ': ' + issue));
  if ((markup.canvas + markup.layout).toLowerCase().indexOf(encodeURIComponent(page.sourceWeb).toLowerCase()) >= 0) {
    issues.push(page.title + ': URL-encoded source-site configuration requires a supported control-specific reference adapter.');
  }
  markup.references.concat(Object.keys(snapshot.metadata).map(name => {
    const value = snapshot.metadata[name];
    return typeof value === 'string' ? value : typeof value === 'object' ? value.Url : '';
  })).forEach(reference => {
    if (!reference || reference.charAt(0) !== '/' && !/^https?:\/\//i.test(reference)) { return; }
    const url = new URL(reference, page.sourceWeb + '/');
    if (pagePlatformAsset(url, source)) {
      replacements.push({ source: url.href, target: new URL(target).origin + url.pathname + url.search + url.hash });
      return;
    }
    if (url.origin !== source.origin || url.pathname.toLowerCase().indexOf(sourceRoot.toLowerCase() + '/') !== 0) { return; }
    const path = decodeURIComponent(url.pathname).toLowerCase();
    const known = replacements.some(value => value.source.toLowerCase() === path) ||
      roots.some(root => path === root || path.indexOf(root + '/') === 0);
    if (!known) { issues.push(page.title + ': unresolved source-site reference ' + url.pathname); }
  });
  const identity = (value: Object, key: string = '', depth: number = 0, path: string = 'metadata'): void => {
    if (depth > 16) { issues.push(page.title + ': nested identity configuration exceeds the supported inspection depth.'); return; }
    if (typeof value === 'string') {
      if (/^\s*[\[{]\s*["{[]/.test(value)) {
        try { identity(JSON.parse(value), key, depth + 1, path); } catch (error) {
          issues.push(page.title + ': serialized identity configuration could not be inspected: ' + error.message);
        }
      }
      if (/(?:list|library|view|web|site)(?:id|guid|name)$/i.test(key) && /^[{]?[a-f0-9-]{36}[}]?$/i.test(value) &&
          !replacements.some(entry => entry.source.toLowerCase() === String(value).replace(/[{}]/g, '').toLowerCase()) &&
          verifiedReferences[path] !== value.replace(/[{}]/g, '').toLowerCase()) {
        issues.push(page.title + ': unresolved ' + key + ' reference ' + value + '. Verify the source list/view and its solution mapping before cross-site deployment.');
      }
    } else if (typeof value === 'number' && value !== 0 && /(?:user|principal|author|group)id$/i.test(key)) {
      issues.push(page.title + ': site-local identity ' + key + ' requires explicit remapping.');
    } else if (value && typeof value === 'object') {
      Object.keys(value).forEach(name => identity((value as { [name: string]: Object })[name], name, depth + 1, path + '.' + name));
    }
  };
  markup.controls.forEach((control, index) => identity(control.properties, '', 0, 'controls.' + index + '.properties'));
  identity(snapshot.metadata);
  const replace = (value: string): string => {
    let result = value;
    const absolute = replacements.concat(replacements.filter(entry => entry.source.charAt(0) === '/')
      .map(entry => ({ source: source.origin + entry.source, target: new URL(target).origin + entry.target })))
      .concat([{ source: page.sourceWeb, target }]);
    const urls = absolute.concat(absolute.filter(entry => /^(?:https?:\/\/|\/)/i.test(entry.source))
      .map(entry => ({ source: encodeURI(entry.source), target: encodeURI(entry.target) })));
    const entries = urls.concat(urls.map(entry => ({ source: entry.source.replace(/\//g, '\\/'), target: entry.target.replace(/\//g, '\\/') })))
      .sort((a, b) => b.source.length - a.source.length);
    const mapped: { [source: string]: string } = {};
    entries.forEach(entry => {
      const key = entry.source.toLowerCase();
      if (mapped[key] !== undefined && mapped[key] !== entry.target) { issues.push(page.title + ': ambiguous source reference ' + entry.source); }
      mapped[key] = entry.target;
    });
    const patterns = entries.map(entry => entry.source.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
    if (patterns.length) {
      result = result.replace(new RegExp('(?:' + patterns.join('|') + ')(?=$|[^A-Za-z0-9_-])', 'gi'), match => mapped[match.toLowerCase()]);
    }
    return result;
  };
  const values: { [name: string]: Object | string | number | boolean } = {
    CanvasContent1: replace(markup.canvas), LayoutWebpartsContent: replace(markup.layout), Title: page.title, PromotedState: 0
  };
  Object.keys(snapshot.metadata).forEach(name => {
    const value = snapshot.metadata[name];
    values[name] = typeof value === 'string' ? replace(value) : typeof value === 'object'
      ? { __metadata: { type: 'SP.FieldUrlValue' }, Url: replace(value.Url), Description: value.Description } : value;
  });
  values.Title = page.title;
  return values;
}

export function pageFingerprint(value: Object): string { return sha256(JSON.stringify(value)); }
