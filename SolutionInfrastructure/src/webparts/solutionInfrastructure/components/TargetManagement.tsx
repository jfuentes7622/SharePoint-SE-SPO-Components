import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { ManagerModal } from './ManagerDialog';

export function targetManagementButton(label: string, icon: string, action: () => void,
  disabled: boolean = false, mode: string = 'text'): JSX.Element {
  return <button type="button" className={'gc-command-button' + (mode === 'icon' ? ' gc-command-button-icon-only' : '')}
    style={{ display: 'inline-flex', alignItems: 'center', justifyContent: 'center' }}
    title={label} aria-label={label} disabled={disabled} onClick={action}>
    {mode === 'text' ? label : <span className="gc-command-content">
      <i className={'ms-Icon ms-Icon--' + icon} aria-hidden="true" />
      <span className={mode === 'icon' ? 'gc-visually-hidden' : ''}>{label}</span>
    </span>}
  </button>;
}

export interface ITargetManagementListProps {
  title: string; help: string; empty: string; disabled: boolean; addDisabled?: boolean; mode?: string;
  reloadLabel: string; reloadDisabled?: boolean; onReload: () => void;
  items: { id: string; label: string; details: React.ReactNode }[];
  onAdd: () => void; onEdit: (id: string) => void; onDelete: (id: string) => void;
}
export function TargetManagementList(props: ITargetManagementListProps): JSX.Element {
  return <section aria-label={props.title}>
    <h3>{props.title}</h3><p>{props.help}</p>
    <div className="sim-toolbar">{targetManagementButton(strings.TargetManageAdd, 'Add', props.onAdd,
      props.disabled || props.addDisabled, props.mode)}
      {targetManagementButton(props.reloadLabel, 'Refresh', props.onReload, props.reloadDisabled, props.mode)}
    </div>
    {!props.items.length && <p>{props.empty}</p>}
    <ul style={{ listStyle: 'none', margin: 0, padding: 0 }}>{props.items.map(item => <li key={item.id}
      style={{ border: '1px solid #8a8886', borderRadius: 4, padding: 16, marginTop: 12 }}>
      <h4 style={{ marginTop: 0 }}>{item.label}</h4>{item.details}
      <div className="sim-toolbar" role="group" aria-label={item.label}>
        {targetManagementButton(strings.TargetManageEdit, 'Edit', () => props.onEdit(item.id), props.disabled, props.mode)}
        {targetManagementButton(strings.TargetManageDelete, 'Delete', () => props.onDelete(item.id), props.disabled, props.mode)}
      </div>
    </li>)}</ul>
  </section>;
}

export interface ITargetManagementDialogProps {
  title: string; help: string; error: string; busy: boolean; useSiteTheme?: boolean; mode?: string;
  onClose: () => void; children?: React.ReactNode;
}
export function TargetManagementDialog(props: ITargetManagementDialogProps): JSX.Element {
  return <ManagerModal title={props.title} help={props.help} className="sim-target-management"
    useSiteTheme={props.useSiteTheme} onClose={() => { if (!props.busy) { props.onClose(); } }}>
    <div className="sim-dialog-body" aria-busy={props.busy}>
      {!!props.error && <p className="sim-error" role="alert">{props.error}</p>}
      {props.busy && <p role="status">{strings.GlobalWorking}</p>}
      <fieldset disabled={props.busy} style={{ border: 0, margin: 0, padding: 0 }}>
        <legend className="gc-visually-hidden">{props.title}</legend>{props.children}
      </fieldset>
    </div>
    <footer className="sim-toolbar">{targetManagementButton(strings.TargetManageCancel, 'Cancel',
      props.onClose, props.busy, props.mode)}</footer>
  </ManagerModal>;
}
