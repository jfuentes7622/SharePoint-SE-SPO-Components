import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';
import { compileExpression, evaluateExpression, insertField, ISourceExpressionPlan } from '../../../../../scripts/generated-values';
import { DataImportSource } from '../dataEngine';

export interface IImportExpressionEditorProps {
  label: string; source: DataImportSource; expression: string; onChange: (expression: string) => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}

export class ImportExpressionEditor extends React.Component<IImportExpressionEditorProps, { selectedFunction: string }> {
  private input: HTMLTextAreaElement;
  public constructor(props: IImportExpressionEditorProps) {
    super(props); this.state = { selectedFunction: 'TRIM' };
  }
  private example(name: string): string {
    const examples: { [name: string]: string } = {
      TRIM: 'TRIM(" text ")', UPPER: 'UPPER("text")', LOWER: 'LOWER("TEXT")',
      JOINNONEMPTY: 'JOINNONEMPTY(" ", "First", "Last")',
      REPLACE: 'REPLACE("old text", "old", "new")', COALESCE: 'COALESCE("", "fallback")'
    };
    return examples[name];
  }
  private insert(sourceField?: string): void {
    const formula = this.props.expression || '';
    const start = this.input ? this.input.selectionStart : formula.length;
    const end = this.input ? this.input.selectionEnd : start;
    const before = formula.slice(0, start); const after = formula.slice(end);
    const expression = sourceField !== undefined ? insertField(formula, sourceField, start, end, true) :
      before + (/[\]'")]\s*$/.test(before) ? ' + ' : '') + this.example(this.state.selectedFunction) +
      (/^\s*[\[('"]/.test(after) ? ' + ' : '') + after;
    const position = expression.length - after.length - (/^\s*[\[('"]/.test(after) ? 3 : 0);
    this.props.onChange(expression);
    if (this.input) {
      this.input.focus();
      this.input.value = expression;
      this.input.setSelectionRange(position, position);
    }
  }
  public render(): JSX.Element {
    let plan: ISourceExpressionPlan; let error = '';
    try { plan = compileExpression(this.props.source.columns, this.props.expression); } catch (failure) { error = failure.message; }
    return <div role="group" aria-label={this.props.label + ' - ' + strings.DataImportExpression}>
      <label className="sim-input">{this.props.label + ' - ' + strings.DataImportExpression}
        <textarea rows={2} maxLength={4096} ref={element => { this.input = element; }} value={this.props.expression || ''}
          onChange={event => this.props.onChange(event.currentTarget.value)} />
      </label>
      <div className="sim-grid">
        <label className="sim-input">{strings.DataImportExpressionInsertSource}
          <select value="" onChange={event => { if (event.currentTarget.value !== '') { this.insert(this.props.source.columns[Number(event.currentTarget.value)]); } }}>
            <option value="" aria-selected={true}>{strings.DataImportExpressionChooseSource}</option>
            {this.props.source.columns.map((column, index) => <option key={column} value={String(index)} aria-selected={false}>{column}</option>)}
          </select>
        </label>
        <label className="sim-input">{strings.DataImportExpressionFunction}
          <select value={this.state.selectedFunction} onChange={event => this.setState({ selectedFunction: event.currentTarget.value })}>
            {['TRIM', 'UPPER', 'LOWER', 'JOINNONEMPTY', 'REPLACE', 'COALESCE'].map(name =>
              <option key={name} value={name} aria-selected={this.state.selectedFunction === name}>{name}</option>)}
          </select>
        </label>
      </div>
      {this.props.renderButton(strings.DataImportExpressionInsertFunction, 'Add', () => this.insert())}
      <p className="sim-note">{strings['DataImportExpressionHelp' + this.state.selectedFunction]} <code>{this.example(this.state.selectedFunction)}</code></p>
      <details><summary>{strings.DataImportExpressionSyntax}</summary>
        <code>{'"Ranking-" + [FieldNameHere] + "-Test"'}</code>
        <p>{strings.DataImportExpressionSyntaxHelp}</p><p>{strings.DataImportExpressionValuesHelp}</p>
      </details>
      <details open={true}><summary>{strings.DataImportExpressionPreview}</summary>
        {!!error && <p className="sim-error" role="alert">{this.props.label + ': ' + error}</p>}
        {plan && <div className="sim-import-scroll"><table><thead><tr>
          <th>{strings.DataImportExpressionRow}</th><th>{strings.DataImportExpressionSources}</th><th>{strings.DataImportExpressionResult}</th>
        </tr></thead><tbody>{this.props.source.rows.slice(0, 5).map((row, index) => {
          let result = ''; let failure = '';
          try { result = evaluateExpression(plan, row); } catch (problem) { failure = problem.message; }
          return <tr key={index}><td>{index + 1}</td><td>{plan.references.map(name =>
            <div key={name}><code>{name}</code>: {Object.prototype.hasOwnProperty.call(row, name) ? JSON.stringify(row[name]) : strings.DataImportExpressionMissing}</div>)}</td>
            <td>{failure ? <span className="sim-error">{this.props.label + ', ' + strings.DataImportExpressionRow + ' ' + (index + 1) + ': ' + failure}</span> :
              <code>{JSON.stringify(result)}</code>}</td></tr>;
        })}</tbody></table></div>}
      </details>
    </div>;
  }
}
