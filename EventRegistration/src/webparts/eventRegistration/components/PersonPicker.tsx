import * as React from 'react';
import { IUserInfo } from '../models';
import EventRegistrationService from '../services/EventRegistrationService';
import styles from './EventRegistration.module.scss';

export interface IPersonPickerProps {
  label: string;
  value: number;
  person?: IUserInfo;
  service: EventRegistrationService;
  disabled?: boolean;
  onChange: (person: IUserInfo) => void;
  command: (label: string, icon: string, action: () => void, disabled?: boolean) => React.ReactNode;
}
export interface IPersonPickerState {
  query: string; results: IUserInfo[]; selected?: IUserInfo; loading: boolean; error: string;
}

export default class PersonPicker extends React.Component<IPersonPickerProps, IPersonPickerState> {
  private sequence: number = 0;
  private timer: number;
  private disposed: boolean = false;
  constructor(props: IPersonPickerProps) {
    super(props);
    this.state = { query: '', results: [], selected: props.person, loading: false, error: '' };
  }
  public componentDidMount(): void { this.loadSelected(); }
  public componentDidUpdate(previous: IPersonPickerProps): void {
    if (previous.value !== this.props.value || previous.service !== this.props.service) { this.loadSelected(); }
  }
  public componentWillUnmount(): void {
    this.disposed = true; this.sequence++; window.clearTimeout(this.timer);
  }
  private fail(error: Error, sequence: number): void {
    if (this.disposed || sequence !== this.sequence) { return; }
    console.error('[EventRegistrationPersonPicker]', error);
    this.setState({ loading: false, error: error.message });
  }
  private loadSelected(): void {
    window.clearTimeout(this.timer);
    var sequence = ++this.sequence;
    var person = this.props.person && this.props.person.id === this.props.value ? this.props.person : undefined;
    this.setState({ query: '', results: [], selected: person, loading: !person && this.props.value > 0, error: '' });
    if (person || !this.props.value) { return; }
    this.props.service.getPerson(this.props.value).then((selected): void => {
      if (!this.disposed && sequence === this.sequence) { this.setState({ selected: selected, loading: false }); }
    }).catch((error: Error): void => this.fail(error, sequence));
  }
  private search(query: string): void {
    window.clearTimeout(this.timer);
    var sequence = ++this.sequence;
    this.setState({ query: query, results: [], error: '', loading: query.trim().length >= 2 });
    if (query.trim().length < 2) { return; }
    this.timer = window.setTimeout((): void => {
      this.props.service.searchPeople(query.trim()).then((results): void => {
        if (!this.disposed && sequence === this.sequence) { this.setState({ results: results, loading: false }); }
      }).catch((error: Error): void => this.fail(error, sequence));
    }, 300);
  }
  private select(person: IUserInfo): void {
    var sequence = ++this.sequence;
    window.clearTimeout(this.timer);
    this.setState({ loading: true, error: '' });
    this.props.service.resolvePerson(person).then((selected): void => {
      if (this.disposed || sequence !== this.sequence) { return; }
      this.setState({ selected: selected, query: '', results: [], loading: false });
      this.props.onChange(selected);
    }).catch((error: Error): void => this.fail(error, sequence));
  }
  public render(): React.ReactElement<IPersonPickerProps> {
    return <div className={styles.attendeePicker}>
      <label className={styles.field}>{this.props.label}
        <input type="search" aria-label={this.props.label} value={this.state.query} maxLength={200}
          placeholder="Search By Name Or Email" disabled={this.props.disabled}
          onChange={(event: React.FormEvent<HTMLInputElement>): void => this.search(event.currentTarget.value)} />
      </label>
      {this.state.selected && this.state.selected.id === this.props.value && <p>
        {'Selected: ' + this.state.selected.title + (this.state.selected.email ? ' (' + this.state.selected.email + ')' : '')}
      </p>}
      <div role="status" aria-live="polite">{this.state.loading ? 'Searching / Resolving...'
        : this.state.query.trim().length >= 2 && !this.state.error && !this.state.results.length
          ? 'No matching people found. Try a full name or email.' : 'Enter at least two characters to find a person.'}</div>
      {this.state.error && <p role="alert" className={styles.error}>{this.state.error}</p>}
      <div className={styles.actions} role="group" aria-label={this.props.label + ' Search Results'}>
        {this.state.results.map((person): React.ReactNode => <span key={person.loginName}>
          {this.props.command(person.title + (person.email ? ' (' + person.email + ')' : ''), 'AddFriend',
            (): void => this.select(person), this.props.disabled || this.state.loading)}
        </span>)}
      </div>
    </div>;
  }
}
