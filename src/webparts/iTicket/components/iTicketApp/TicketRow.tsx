import * as React from 'react';
import { ITicket } from '../../interfaces/ITicket';
import { IColumnDisplayConfig, IStatusFilterConfig } from '../../interfaces/IConfigModels';
import { useTranslation } from '../../context/LanguageContext';
import { createTicketFieldRenderer, getTicketStatusBadge } from './ticketFieldRenderer';

export interface ITicketRowProps {
  ticket: ITicket;
  columns?: IColumnDisplayConfig[];
  statusFilters?: IStatusFilterConfig[];
  onOpen?: (id: number) => void;
}

/** Renders one ticket using the administrator-configured visible column order. */
export const TicketRow: React.FC<ITicketRowProps> = ({
  ticket,
  columns,
  statusFilters,
  onOpen
}: ITicketRowProps): React.ReactElement => {
  const { t } = useTranslation();

  const badge = getTicketStatusBadge(ticket, statusFilters, t);
  const renderCellContent = createTicketFieldRenderer(ticket, badge, t);

  const visibleCols = (columns || []).filter(c => c.visible).sort((a, b) => a.order - b.order);

  // Fallback if no columns configured
  if (visibleCols.length === 0) {
    return (
      <tr onClick={(): void => onOpen?.(ticket.id)} data-id={ticket.id}>
        <td>{renderCellContent('title')}</td>
        <td>{renderCellContent('requester')}</td>
        <td>{renderCellContent('status')}</td>
        <td>{renderCellContent('category')}</td>
        <td>{renderCellContent('treatedBy')}</td>
        <td>{renderCellContent('dueDate')}</td>
        <td>{renderCellContent('created')}</td>
      </tr>
    );
  }

  return (
    <tr onClick={(): void => onOpen?.(ticket.id)} data-id={ticket.id}>
      {visibleCols.map(col => (
        <td key={col.internalName}>{renderCellContent(col.internalName)}</td>
      ))}
    </tr>
  );
};

export default TicketRow;
