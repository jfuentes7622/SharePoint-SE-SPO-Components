import { sha256 } from 'js-sha256';
import { SolutionDefinition, Binding, ManagedColumnPolicy, clone, equal, newId, resourceTitle } from './engine';
import { managedColumnDefinition, managedPolicyFingerprint } from './managedColumns';
import { AccessTransport, AccessPrincipal, AccessCandidate, AccessRole, ManagerAccess, ManagerAccessPlan } from './managerAccess';
import { validateSolutionSecurityRole } from './SolutionSecurityStore';
import { storageFieldMatches } from './storageFields';

export interface MakerSource { solution: SolutionDefinition; bindings: Binding[]; policy: ManagedColumnPolicy; }
export interface MakerResourceMetadata {
  resourceId: string; name: string; kind: string; url: string; listId?: string;
  fields: Object[]; views: { id: string; title: string; fields: string[] }[];
}
export interface MakerProjection {
  formatVersion: number; solutionId: string; releaseId: string; webUrl: string;
  policyRevision: number; policyFingerprint: string; resources: MakerResourceMetadata[]; fingerprint: string;
}
export interface MakerStorageReview { access: ManagerAccessPlan; projection: MakerProjection; }
export interface MakerConfiguration {
  configurationId: string; resourceId: string; controlType: string; schemaVersion: number;
  metadataPublicationId: string; settings: Object;
}
export interface MakerConfigurationRecord { value: MakerConfiguration; itemId: number; etag: string; }
export interface MakerPublication {
  formatVersion: number; solutionId: string; webUrl: string; policyRevision: number;
  publicationId: string; releaseId: string; fingerprint: string; resourceCount: number; resourceItemIds: number[];
}
interface MakerList {
  Id: string; Title: string; Description: string; BaseTemplate: number; EnableVersioning: boolean;
  ReadSecurity: number; WriteSecurity: number; ListItemEntityTypeFullName: string;
}
interface MakerField {
  InternalName: string; EntityPropertyName: string; TypeAsString: string; ReadOnlyField: boolean;
  RichText?: boolean; AppendOnly?: boolean; Indexed: boolean; EnforceUniqueValues: boolean;
}
interface MakerItem { Id: number; __metadata: { etag: string }; [name: string]: Object; }
interface MakerContainer {
  title: string; fields: { name: string; type: string; unique?: boolean; indexed?: boolean }[];
}
const maximumJson = 55000;
function quote(value: string): string { return encodeURIComponent(value.replace(/'/g, "''")); }
function listPath(title: string): string { return "/web/lists/getByTitle('" + quote(title) + "')"; }
function id(value: string): void {
  if (typeof value !== 'string' || !/^[a-z0-9][a-z0-9_-]{0,63}$/i.test(value) ||
      /^(?:__proto__|constructor|prototype)$/i.test(value)) { throw new Error('Invalid Maker configuration identity.'); }
}
function json(value: Object): string {
  const result = JSON.stringify(value);
  if (!result || result.length > maximumJson) { throw new Error('Maker JSON exceeds the 55,000-character limit. Nothing was truncated.'); }
  return result;
}
function object(value: Object): void {
  if (!value || typeof value !== 'object' || Array.isArray(value)) { throw new Error('Configuration settings must be a JSON object.'); }
  const text = json(value);
  if (/"(?:__proto__|constructor|prototype)"\s*:/.test(text)) { throw new Error('Configuration contains an unsafe property name.'); }
}
function itemId(value: number): void {
  if (typeof value !== 'number' || value <= 0 || !isFinite(value) || Math.floor(value) !== value) {
    throw new Error('SharePoint returned an invalid Maker item identity.');
  }
}
function etag(value: string): void {
  if (typeof value !== 'string' || !value || value === '*' || /[\r\n]/.test(value)) {
    throw new Error('Reload the configuration to obtain its exact SharePoint ETag.');
  }
}

export function makerProjection(source: MakerSource, webUrl: string): MakerProjection {
  const solution = managedColumnDefinition(source.solution, source.policy);
  if (!solution.releaseId) { throw new Error('Publish a solution snapshot before reviewing Maker metadata.'); }
  const resources = solution.resources.map(resource => {
    const binding = source.bindings.filter(value => value.resourceId === resource.id)[0];
    const builtIns: Object[] = [
      { internalName: 'ID', title: 'ID', type: 'Number', readOnly: true },
      { internalName: 'Title', title: (resource.builtInOverrides || [])[0] && resource.builtInOverrides[0].title || 'Title',
        type: 'Text', readOnly: false, required: undefined },
      { internalName: 'Created', title: 'Created', type: 'DateTime', readOnly: true },
      { internalName: 'Modified', title: 'Modified', type: 'DateTime', readOnly: true },
      { internalName: 'Author', title: 'Created By', type: 'User', readOnly: true },
      { internalName: 'Editor', title: 'Modified By', type: 'User', readOnly: true }
    ];
    if (resource.kind === 'library') {
      builtIns.push({ internalName: 'FileLeafRef', title: 'File Name', type: 'Text', readOnly: true });
    }
    return {
      resourceId: resource.id, name: resourceTitle(solution, resource), kind: resource.kind, url: resource.url,
      ...(binding ? { listId: binding.listId } : {}),
      fields: builtIns.concat(resource.fields.map(field => ({
        id: field.id, internalName: field.internalName, title: field.title, type: field.type,
        description: field.description || '', required: field.required, indexed: field.indexed,
        choices: field.choices.slice(), defaultValue: field.defaultValue,
        lookupResourceId: field.lookupResourceId, lookupField: field.lookupField,
        dateTimeFormat: field.dateTimeFormat, userSelectionMode: field.userSelectionMode, noteTextMode: field.noteTextMode,
        enforceUniqueValues: field.enforceUniqueValues === true, readOnly: false
      }))),
      views: resource.views.map(view => ({ id: view.id, title: view.title, fields: view.fields.slice() }))
    };
  });
  resources.forEach(resource => json(resource));
  const projection = {
    formatVersion: 1, solutionId: solution.id, releaseId: solution.releaseId, webUrl,
    policyRevision: source.policy.revision, policyFingerprint: managedPolicyFingerprint(source.policy), resources
  };
  return { ...projection, fingerprint: sha256(JSON.stringify(projection)) };
}

export class MakerStorage {
  public readonly configurationsTitle: string;
  public readonly metadataTitle: string;
  private readonly marker: string;
  private readonly containers: MakerContainer[];
  private access: ManagerAccess;
  private reviewed: MakerStorageReview;
  public constructor(private transport: AccessTransport, public readonly webUrl: string, prefix: string,
    public readonly solutionId: string, private source: () => Promise<MakerSource>) {
    id(solutionId);
    const stem = prefix + 'Maker' + sha256(solutionId).slice(0, 20);
    this.configurationsTitle = stem + 'Configurations';
    this.metadataTitle = stem + 'Metadata';
    this.marker = '[SPS-SIM-MAKER:1:' + prefix + ':' + solutionId + ']';
    const text = (name: string, unique: boolean = false, indexed: boolean = false): { name: string; type: string; unique: boolean; indexed: boolean } =>
      ({ name, type: 'Text', unique, indexed: indexed || unique });
    this.containers = [
      { title: this.configurationsTitle, fields: [text('ConfigurationId', true), text('ResourceId', false, true), text('ControlType'),
        text('MetadataPublicationId'), { name: 'SchemaVersion', type: 'Number' }, { name: 'SettingsJson', type: 'Note' }] },
      { title: this.metadataTitle, fields: [text('MetadataKey', true), text('PublicationId', false, true), text('ResourceId', false, true),
        text('ReleaseId'), text('RecordType', false, true), { name: 'PayloadJson', type: 'Note' }] }
    ];
  }
  public async search(query: string): Promise<AccessCandidate[]> {
    return new ManagerAccess(this.transport, this.webUrl, '', '').search(query);
  }
  public async resolve(candidate: AccessCandidate): Promise<AccessPrincipal> {
    return new ManagerAccess(this.transport, this.webUrl, '', '').resolve(candidate);
  }
  private async container(container: MakerContainer, required: boolean): Promise<MakerList> {
    const rows = await this.transport.collection<MakerList>('/web/lists?$select=Id,Title,Description,BaseTemplate,EnableVersioning,' +
      "ReadSecurity,WriteSecurity,ListItemEntityTypeFullName&$filter=Title eq '" + quote(container.title) + "'");
    if (!rows.length && !required) { return undefined; }
    if (rows.length !== 1) { throw new Error('Maker storage is missing or ambiguous: ' + container.title); }
    const row = rows[0];
    if (!row.Description || row.Description.indexOf(this.marker + ' ') !== 0 || row.BaseTemplate !== 100 ||
        !row.EnableVersioning || row.ReadSecurity !== 1 || row.WriteSecurity !== 1 || !row.ListItemEntityTypeFullName) {
      throw new Error('Maker storage ownership, list type, versioning or item access is invalid: ' + container.title);
    }
    return row;
  }
  private async properties(container: MakerContainer, allowMissing: boolean = false): Promise<{ [name: string]: string }> {
    const fields = await this.transport.collection<MakerField>(listPath(container.title) + '/fields');
    const result: { [name: string]: string } = {};
    for (const definition of container.fields) {
      const matches = fields.filter(candidate => storageFieldMatches(candidate, definition.name));
      const field = matches[0];
      if (!field && allowMissing) { continue; }
      if (matches.length !== 1 || field.TypeAsString !== definition.type || field.ReadOnlyField !== false ||
          definition.type === 'Note' && (field.RichText !== false || field.AppendOnly !== false) ||
          definition.indexed && field.Indexed !== true || definition.unique && field.EnforceUniqueValues !== true ||
          !/^[a-z_][a-z0-9_]{0,127}$/i.test(field.EntityPropertyName) ||
          /^(?:__metadata|__proto__|constructor|prototype|id)$/i.test(field.EntityPropertyName) ||
          Object.keys(result).some(key => result[key].toLowerCase() === field.EntityPropertyName.toLowerCase())) {
        throw new Error('Maker storage field is missing or incompatible: ' + container.title + '/' + definition.name);
      }
      result[definition.name] = field.EntityPropertyName;
    }
    return result;
  }
  public async review(principals: AccessPrincipal[]): Promise<MakerStorageReview> {
    this.reviewed = undefined;
    const projection = makerProjection(await this.source(), this.webUrl);
    const roles = await this.transport.collection<AccessRole>('/web/roledefinitions?$select=Id,Name,RoleTypeKind,BasePermissions');
    const contributors = roles.filter(role => role.RoleTypeKind === 3);
    if (contributors.length !== 1) { throw new Error('A unique built-in Contribute permission level is required.'); }
    validateSolutionSecurityRole(contributors[0], 'Contribute');
    for (const container of this.containers) {
      if (await this.container(container, false)) { await this.properties(container, true); }
    }
    const transport: AccessTransport = { ...this.transport,
      validateRole: (role, readOnly) => validateSolutionSecurityRole(role, readOnly ? 'Read' : 'Contribute') };
    this.access = new ManagerAccess(transport, this.webUrl, '', '', {
      marker: this.marker, editRoleName: contributors[0].Name, fullPrincipals: [],
      containers: this.containers.map((container, index) => ({
        title: container.title, template: 100, roleType: index === 0 ? 3 : 2,
        readSecurity: 1, writeSecurity: 1, versioning: true
      }))
    });
    const access = await this.access.preview('initialize', principals);
    this.reviewed = clone({ access, projection });
    return clone(this.reviewed);
  }
  private async initialize(): Promise<void> {
    for (const container of this.containers) {
      if (!await this.container(container, false)) {
        await this.transport.request('/web/lists', 'POST', JSON.stringify({
          __metadata: { type: 'SP.List' }, Title: container.title, Description: this.marker + ' Maker integration storage',
          BaseTemplate: 100, EnableVersioning: true, OnQuickLaunch: false
        }));
      }
      const path = listPath(container.title);
      const fields = await this.transport.collection<MakerField>(path + '/fields');
      for (const field of container.fields) {
        if (!fields.some(value => storageFieldMatches(value, field.name))) {
          const title = field.name.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/\bId\b/g, 'ID').replace(/\bJson\b/g, 'JSON');
          await this.transport.request(path + '/fields/createFieldAsXml', 'POST', JSON.stringify({
            parameters: { __metadata: { type: 'SP.XmlSchemaFieldCreationInformation' }, Options: 8,
              SchemaXml: '<Field Type="' + field.type + '" Name="' + field.name + '" StaticName="' + field.name +
                '" DisplayName="' + title + '"' + (field.type === 'Note' ? ' RichText="FALSE" AppendOnly="FALSE"' : '') +
                (field.indexed ? ' Indexed="TRUE"' : '') + (field.unique ? ' EnforceUniqueValues="TRUE"' : '') + ' />' }
          }));
        }
      }
      await this.container(container, true);
      await this.properties(container);
    }
  }
  public async apply(review: MakerStorageReview): Promise<void> {
    if (!this.reviewed || !equal(review, this.reviewed) || !this.access) { throw new Error('Review Maker storage access again before applying.'); }
    this.reviewed = undefined;
    if (!equal(review.projection, makerProjection(await this.source(), this.webUrl))) {
      throw new Error('Published design, destination bindings or managed columns changed. Review Maker storage again.');
    }
    await this.access.beforeInitialization(review.access);
    await this.initialize();
    await this.access.apply(review.access);
  }
  public async status(): Promise<{ configurations: string; metadata: string; ready: boolean }> {
    let ready = true;
    for (const container of this.containers) {
      if (await this.container(container, false)) { await this.properties(container); } else { ready = false; }
    }
    return { configurations: this.configurationsTitle, metadata: this.metadataTitle, ready };
  }
  private async row(container: MakerContainer, key: string, property: string): Promise<{ item?: MakerItem; properties: { [name: string]: string }; list: MakerList }> {
    const list = await this.container(container, true);
    const properties = await this.properties(container);
    const items = await this.transport.collection<MakerItem>(listPath(container.title) + '/items?$filter=' + properties[property] + " eq '" + quote(key) + "'");
    if (items.length > 1) { throw new Error('Duplicate Maker storage key. No record was selected.'); }
    const item = items[0];
    if (item) { itemId(item.Id); etag(item.__metadata && item.__metadata.etag); }
    return { item, properties, list };
  }
  public async publication(): Promise<MakerPublication> {
    const row = await this.row(this.containers[1], 'current', 'MetadataKey');
    if (!row.item) { throw new Error('Publish Maker metadata before saving configurations.'); }
    const value: MakerPublication = JSON.parse(String(row.item[row.properties.PayloadJson]));
    id(value.publicationId); id(value.releaseId);
    if (value.formatVersion !== 1 || value.solutionId !== this.solutionId || value.webUrl !== this.webUrl ||
        row.item[row.properties.RecordType] !== 'manifest' || row.item[row.properties.PublicationId] !== value.publicationId ||
        row.item[row.properties.ReleaseId] !== value.releaseId ||
        !Array.isArray(value.resourceItemIds) || value.resourceCount !== value.resourceItemIds.length ||
        value.resourceItemIds.some((item, index) => value.resourceItemIds.indexOf(item) !== index) ||
        !/^[a-f0-9]{64}$/.test(value.fingerprint)) { throw new Error('Invalid Maker publication manifest.'); }
    value.resourceItemIds.forEach(itemId);
    return value;
  }
  public async publishMetadata(expected: MakerProjection): Promise<MakerPublication> {
    await this.transport.manageLists();
    const metadata = await this.container(this.containers[1], true);
    const path = "/web/lists(guid'" + metadata.Id + "')";
    await this.transport.managePermissions(path);
    const inheritance = await this.transport.request<{ HasUniqueRoleAssignments: boolean }>(path + '?$select=HasUniqueRoleAssignments');
    const grants = await this.transport.collection<{ RoleDefinitionBindings: { results: AccessRole[] } }>(
      path + '/roleassignments?$expand=RoleDefinitionBindings');
    if (!inheritance || inheritance.HasUniqueRoleAssignments !== true || !grants.length) {
      throw new Error('Review and apply dedicated Maker storage permissions before publishing metadata.');
    }
    grants.forEach(grant => {
      if (!grant.RoleDefinitionBindings || !Array.isArray(grant.RoleDefinitionBindings.results) || !grant.RoleDefinitionBindings.results.length) {
        throw new Error('Maker metadata permissions could not be verified.');
      }
      grant.RoleDefinitionBindings.results.forEach(role =>
        validateSolutionSecurityRole(role, role.RoleTypeKind === 5 ? 'FullControl' : 'Read'));
    });
    const children = await this.transport.collection<{ Id: number; HasUniqueRoleAssignments: boolean }>(
      path + '/items?$select=Id,HasUniqueRoleAssignments&$top=200');
    children.forEach(child => {
      itemId(child.Id);
      if (child.HasUniqueRoleAssignments !== false) {
        throw new Error('Review and repair uniquely secured Maker metadata items before publishing.');
      }
    });
    const current = makerProjection(await this.source(), this.webUrl);
    if (!equal(current, expected)) { throw new Error('Maker metadata review is stale. Review the current published design again.'); }
    const container = this.containers[1];
    const row = await this.row(container, 'current', 'MetadataKey');
    const properties = row.properties;
    const publicationId = newId();
    const resourceItemIds: number[] = [];
    for (const resource of current.resources) {
      const saved = await this.transport.request<MakerItem>(listPath(container.title) + '/items', 'POST', JSON.stringify({
        __metadata: { type: row.list.ListItemEntityTypeFullName }, Title: resource.name,
        [properties.MetadataKey]: publicationId + ':' + resource.resourceId,
        [properties.PublicationId]: publicationId, [properties.ResourceId]: resource.resourceId,
        [properties.ReleaseId]: current.releaseId, [properties.RecordType]: 'resource', [properties.PayloadJson]: json(resource)
      }));
      itemId(saved && saved.Id); resourceItemIds.push(saved.Id);
      const readback = await this.row(container, publicationId + ':' + resource.resourceId, 'MetadataKey');
      if (!readback.item || readback.item.Id !== saved.Id || readback.item[properties.RecordType] !== 'resource' ||
          readback.item[properties.PublicationId] !== publicationId || readback.item[properties.ResourceId] !== resource.resourceId ||
          readback.item[properties.ReleaseId] !== current.releaseId ||
          !equal(JSON.parse(String(readback.item[properties.PayloadJson])), resource)) {
        throw new Error('Maker resource metadata verification failed. New rows are inactive; the current publication was not advanced.');
      }
    }
    if (!equal(current, makerProjection(await this.source(), this.webUrl))) {
      throw new Error('Published metadata changed during export. New rows are inactive; the current publication was not advanced.');
    }
    const publication = { formatVersion: 1, solutionId: this.solutionId, webUrl: this.webUrl, policyRevision: current.policyRevision,
      publicationId, releaseId: current.releaseId, fingerprint: current.fingerprint,
      resourceCount: resourceItemIds.length, resourceItemIds };
    const body = JSON.stringify({ __metadata: { type: row.list.ListItemEntityTypeFullName }, Title: 'Current Published Metadata',
      [properties.MetadataKey]: 'current', [properties.PublicationId]: publicationId, [properties.ResourceId]: '',
      [properties.ReleaseId]: current.releaseId, [properties.RecordType]: 'manifest', [properties.PayloadJson]: json(publication) });
    await this.transport.request(listPath(container.title) + '/items' + (row.item ? '(' + row.item.Id + ')' : ''),
      row.item ? 'MERGE' : 'POST', body, row.item ? row.item.__metadata.etag : undefined);
    const verified = await this.publication();
    if (!equal(publication, verified)) { throw new Error('Maker metadata publication verification failed. Reload the current manifest.'); }
    return verified;
  }
  public async previewMetadata(): Promise<MakerProjection> { return makerProjection(await this.source(), this.webUrl); }
  public async readConfiguration(configurationId: string): Promise<MakerConfigurationRecord> {
    id(configurationId);
    const row = await this.row(this.containers[0], configurationId, 'ConfigurationId');
    if (!row.item) { return undefined; }
    const properties = row.properties, item = row.item;
    const text = (name: string): string => {
      const result = item[properties[name]];
      if (typeof result !== 'string') { throw new Error('Configuration field is missing or invalid: ' + name); }
      return result;
    };
    const value: MakerConfiguration = { configurationId: text('ConfigurationId'),
      resourceId: text('ResourceId'), controlType: text('ControlType'),
      metadataPublicationId: text('MetadataPublicationId'), schemaVersion: Number(item[properties.SchemaVersion]),
      settings: JSON.parse(text('SettingsJson')) };
    if (typeof item[properties.SchemaVersion] !== 'number') { throw new Error('Configuration schema version is invalid.'); }
    this.validateConfiguration(value);
    return { value, itemId: item.Id, etag: item.__metadata.etag };
  }
  private validateConfiguration(value: MakerConfiguration): void {
    if (!value) { throw new Error('A configuration is required.'); }
    id(value.configurationId); id(value.resourceId); id(value.controlType); id(value.metadataPublicationId);
    if (typeof value.schemaVersion !== 'number' || !isFinite(value.schemaVersion) || Math.floor(value.schemaVersion) !== value.schemaVersion || value.schemaVersion < 1 ||
        value.schemaVersion > 2147483647) { throw new Error('Configuration schema version must be a positive integer.'); }
    object(value.settings);
  }
  public async saveConfiguration(value: MakerConfiguration, expectedEtag: string): Promise<MakerConfigurationRecord> {
    this.validateConfiguration(value);
    const snapshot: MakerConfiguration = { configurationId: value.configurationId, resourceId: value.resourceId,
      controlType: value.controlType, metadataPublicationId: value.metadataPublicationId,
      schemaVersion: value.schemaVersion, settings: clone(value.settings) };
    const publication = await this.publication();
    if (publication.publicationId !== snapshot.metadataPublicationId) { throw new Error('Maker metadata changed. Reload it before saving configuration.'); }
    const properties = await this.properties(this.containers[1]);
    const rows = await this.transport.collection<MakerItem>(listPath(this.metadataTitle) + '/items?$filter=' + properties.PublicationId +
      " eq '" + quote(publication.publicationId) + "' and " + properties.ResourceId + " eq '" + quote(snapshot.resourceId) + "'");
    if (rows.length !== 1 || publication.resourceItemIds.indexOf(rows[0].Id) < 0 ||
        rows[0][properties.RecordType] !== 'resource') { throw new Error('Select a resource in the current published Maker metadata.'); }
    const row = await this.row(this.containers[0], snapshot.configurationId, 'ConfigurationId');
    if (row.item ? row.item.__metadata.etag !== expectedEtag : expectedEtag !== '') {
      throw new Error('Configuration changed or was removed. Reload before saving; no overwrite was attempted.');
    }
    if (row.item) { etag(expectedEtag); }
    const fields = row.properties;
    const body = JSON.stringify({ __metadata: { type: row.list.ListItemEntityTypeFullName }, Title: snapshot.configurationId,
      [fields.ConfigurationId]: snapshot.configurationId, [fields.ResourceId]: snapshot.resourceId,
      [fields.ControlType]: snapshot.controlType, [fields.SchemaVersion]: snapshot.schemaVersion,
      [fields.MetadataPublicationId]: snapshot.metadataPublicationId, [fields.SettingsJson]: json(snapshot.settings) });
    await this.transport.request(listPath(this.configurationsTitle) + '/items' + (row.item ? '(' + row.item.Id + ')' : ''),
      row.item ? 'MERGE' : 'POST', body, row.item ? expectedEtag : undefined);
    const result = await this.readConfiguration(snapshot.configurationId);
    if (!result || !equal(result.value, snapshot)) { throw new Error('Configuration readback did not match the saved values. Reload before retrying.'); }
    return result;
  }
}
