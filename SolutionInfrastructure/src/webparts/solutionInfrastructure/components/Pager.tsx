import * as React from 'react';
import * as strings from 'SolutionInfrastructureWebPartStrings';

export const historyPageSize = 20;
export interface IPagerProps {
  page: number; count: number; onChange: (page: number) => void;
  renderButton: (label: string, icon: string, action: () => void, disabled?: boolean) => JSX.Element;
}
export function Pager(props: IPagerProps): JSX.Element {
  if (!props.count) { return <span hidden={true} />; }
  const pages = Math.ceil(props.count / historyPageSize);
  return <nav className="sim-toolbar sim-pager" aria-label={strings.HistoryPagination}>
    {props.renderButton(strings.HistoryPrevious, 'ChevronLeft', () => props.onChange(props.page - 1), props.page <= 0)}
    <span role="status">{strings.HistoryPage.replace('{0}', String(props.page + 1)).replace('{1}', String(pages)).replace('{2}', String(props.count))}</span>
    {props.renderButton(strings.HistoryNext, 'ChevronRight', () => props.onChange(props.page + 1), props.page >= pages - 1)}
  </nav>;
}
