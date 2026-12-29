import * as React from 'react';
import { ITicket } from '../../interfaces/ITicket';
import { IColumnDisplayConfig, IStatusFilterConfig, DEFAULT_COLUMNS_CONFIG } from '../../interfaces/IConfigModels';
import TicketRow from './TicketRow';
import TicketCard from './TicketCard';
import { getColumnDisplayName } from './ticketFieldRenderer';
import { useTranslation } from '../../context/LanguageContext';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';

export interface ITicketListProps {
  tickets: ITicket[];
  columns?: IColumnDisplayConfig[];
  statusFilters?: IStatusFilterConfig[];
  sortColumn?: string;
  sortAscending?: boolean;
  enableSorting?: boolean;
  onSortChange?: (columnName: string) => void;
  onOpen?: (id: number) => void;
}

/** Displays the configured ticket grid and sends row and sort actions to its parent. */
export const TicketList: React.FC<ITicketListProps> = ({
  tickets,
  columns = DEFAULT_COLUMNS_CONFIG,
  statusFilters,
  sortColumn,
  sortAscending = true,
  enableSorting = true,
  onSortChange,
  onOpen
}: ITicketListProps): React.ReactElement => {
  const { t } = useTranslation();

  const visibleCols: IColumnDisplayConfig[] = React.useMemo(() => {
    const list = (columns && columns.length > 0 ? columns : DEFAULT_COLUMNS_CONFIG)
      .filter((c: IColumnDisplayConfig): boolean => c.visible !== false)
      .sort((a: IColumnDisplayConfig, b: IColumnDisplayConfig): number => a.order - b.order);
    return list.length > 0 ? list : DEFAULT_COLUMNS_CONFIG;
  }, [columns]);

  if (tickets.length === 0) {
    return (
      <div className="empty" id="empty">
        <div className="big">
          <i className="fa-solid fa-magnifying-glass" />
        </div>
        <div>{t(TRANSLATION_KEYS.LIST_NO_MATCHING_TICKETS, 'No matching tickets found.')}</div>
      </div>
    );
  }

  return (
    <>
    <div className="table-wrap" style={{ overflow: 'auto', width: '100%' }}>
      <table>
        <thead>
          <tr>
            {visibleCols.map((col: IColumnDisplayConfig): React.ReactElement => {
              const isSorted: boolean = sortColumn === col.internalName;
              const isSortable: boolean = enableSorting && col.sortable !== false;
              const colDisplayName: string = getColumnDisplayName(col, t);

              return (
                <th
                  key={col.internalName}
                  onClick={(): void => {
                    if (isSortable && onSortChange) {
                      onSortChange(col.internalName);
                    }
                  }}
                  style={{
                    cursor: isSortable ? 'pointer' : 'default',
                    userSelect: 'none'
                  }}
                  className={isSortable ? 'sortable-header' : ''}
                  title={isSortable ? t(TRANSLATION_KEYS.LIST_SORT_BY, colDisplayName) : undefined}
                >
                  <div style={{ display: 'inline-flex', alignItems: 'center', gap: 6 }}>
                    <span>{colDisplayName}</span>
                    {isSortable && (
                      <span
                        style={{
                          fontSize: 11,
                          color: isSorted ? 'var(--accent, #2f6bff)' : 'var(--text-3, #98a1b0)',
                          display: 'inline-flex',
                          alignItems: 'center'
                        }}
                      >
                        {isSorted ? (
                          sortAscending ? (
                            <i className="fa-solid fa-arrow-up" />
                          ) : (
                            <i className="fa-solid fa-arrow-down" />
                          )
                        ) : (
                          <i className="fa-solid fa-sort" style={{ opacity: 0.35 }} />
                        )}
                      </span>
                    )}
                  </div>
                </th>
              );
            })}
          </tr>
        </thead>
        <tbody id="rows">
          {tickets.map((tItem: ITicket): React.ReactElement => (
            <TicketRow
              key={tItem.id}
              ticket={tItem}
              columns={visibleCols}
              statusFilters={statusFilters}
              onOpen={onOpen}
            />
          ))}
        </tbody>
      </table>
    </div>

    {/* Card layout shown instead of the table on narrow screens (see
        .ticket-cards / .table-wrap in ITicket.module.scss). */}
    <div className="ticket-cards">
      {tickets.map((tItem: ITicket): React.ReactElement => (
        <TicketCard
          key={tItem.id}
          ticket={tItem}
          columns={visibleCols}
          statusFilters={statusFilters}
          onOpen={onOpen}
        />
      ))}
    </div>

    </>
  );
};

export default TicketList;
