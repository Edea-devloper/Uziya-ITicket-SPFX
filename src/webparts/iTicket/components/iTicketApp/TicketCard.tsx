import * as React from 'react';
import { ITicket } from '../../interfaces/ITicket';
import { IColumnDisplayConfig, IStatusFilterConfig } from '../../interfaces/IConfigModels';
import { useTranslation } from '../../context/LanguageContext';
import { createTicketFieldRenderer, getTicketStatusBadge, getColumnDisplayName } from './ticketFieldRenderer';

export interface ITicketCardProps {
  ticket: ITicket;
  columns?: IColumnDisplayConfig[];
  statusFilters?: IStatusFilterConfig[];
  onOpen?: (id: number) => void;
}

// Title and status are already surfaced in the card header, so they are
// skipped when building the meta grid below it.
const HEADER_FIELDS: Set<string> = new Set(['title', 'ticket', 'id', 'status', 'ticketstatus']);

/**
 * Compact, tap-to-open ticket summary used in place of the data table on
 * narrow screens (see .ticket-cards in ITicket.module.scss). Renders the
 * same configured columns as TicketRow so both views always show the same
 * information, just laid out for touch instead of a wide table.
 */
/** Compact card presentation of a ticket for layouts that do not use the grid. */
export const TicketCard: React.FC<ITicketCardProps> = ({
  ticket,
  columns,
  statusFilters,
  onOpen
}: ITicketCardProps): React.ReactElement => {
  const { t } = useTranslation();

  const badge = getTicketStatusBadge(ticket, statusFilters, t);
  const renderCellContent = createTicketFieldRenderer(ticket, badge, t);

  const visibleCols: IColumnDisplayConfig[] = (columns || []).filter(c => c.visible).sort((a, b) => a.order - b.order);
  const metaCols: IColumnDisplayConfig[] = visibleCols.filter(
    (col: IColumnDisplayConfig): boolean => !HEADER_FIELDS.has((col.internalName || '').toLowerCase())
  );

  return (
    <div
      className="t-card"
      role="button"
      tabIndex={0}
      onClick={(): void => onOpen?.(ticket.id)}
      onKeyDown={(e: React.KeyboardEvent<HTMLDivElement>): void => {
        if (e.key === 'Enter' || e.key === ' ') {
          e.preventDefault();
          onOpen?.(ticket.id);
        }
      }}
      data-id={ticket.id}
    >
      <div className="t-card-head">
        {renderCellContent('title')}
        <span className={`badge ${badge.cls}`}>{badge.lbl}</span>
      </div>
      {metaCols.length > 0 && (
        <div className="t-card-meta">
          {metaCols.map((col: IColumnDisplayConfig): React.ReactElement => (
            <div className="t-card-field" key={col.internalName}>
              <span className="t-card-label">{getColumnDisplayName(col, t)}</span>
              <div className="t-card-value">{renderCellContent(col.internalName)}</div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
};

export default TicketCard;
