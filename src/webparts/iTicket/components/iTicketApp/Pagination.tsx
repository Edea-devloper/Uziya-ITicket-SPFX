import * as React from 'react';
import { useTranslation } from '../../context/LanguageContext';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';

export interface IPaginationProps {
  currentPage: number;
  totalItems: number;
  pageSize: number;
  onPageChange: (newPage: number) => void;
  onPageSizeChange?: (newPageSize: number) => void;
}

/** Calculates page controls and reports page or page-size changes to the dashboard. */
export const Pagination: React.FC<IPaginationProps> = ({
  currentPage,
  totalItems,
  pageSize,
  onPageChange,
  onPageSizeChange
}: IPaginationProps): React.ReactElement => {
  const { t } = useTranslation();

  const totalPages: number = Math.max(1, Math.ceil(totalItems / pageSize));
  const startItem: number = totalItems === 0 ? 0 : (currentPage - 1) * pageSize + 1;
  const endItem: number = Math.min(currentPage * pageSize, totalItems);

  // Generate page numbers window (e.g. 1 2 3 4 5)
  const getPageNumbers = (): (number | string)[] => {
    const pages: (number | string)[] = [];
    if (totalPages <= 7) {
      for (let i = 1; i <= totalPages; i++) {
        pages.push(i);
      }
    } else {
      if (currentPage <= 4) {
        pages.push(1, 2, 3, 4, 5, '...', totalPages);
      } else if (currentPage >= totalPages - 3) {
        pages.push(1, '...', totalPages - 4, totalPages - 3, totalPages - 2, totalPages - 1, totalPages);
      } else {
        pages.push(1, '...', currentPage - 1, currentPage, currentPage + 1, '...', totalPages);
      }
    }
    return pages;
  };

  return (
    <div className="table-pagination">
      <div className="pagination-info">
        <span>
          {t(TRANSLATION_KEYS.PAGINATION_SHOWING, 'Showing')} <b>{startItem}</b> {t(TRANSLATION_KEYS.PAGINATION_TO, 'to')} <b>{endItem}</b> {t(TRANSLATION_KEYS.PAGINATION_OF, 'of')} <b>{totalItems}</b> {t(TRANSLATION_KEYS.PAGINATION_TICKETS, 'tickets')}
        </span>
        {onPageSizeChange && (
          <div className="pagination-pagesize">
            <span>{t(TRANSLATION_KEYS.PAGINATION_PER_PAGE, 'Per page:')}</span>
            <select
              value={pageSize}
              onChange={(e: React.ChangeEvent<HTMLSelectElement>): void =>
                onPageSizeChange(Number(e.target.value))
              }
            >
              <option value={5}>5</option>
              <option value={10}>10</option>
              <option value={15}>15</option>
              <option value={20}>20</option>
              <option value={25}>25</option>
              <option value={50}>50</option>
              <option value={100}>100</option>
            </select>
          </div>
        )}
      </div>

      {totalPages > 1 && (
        <div className="pagination-controls">
          <button
            type="button"
            className="pg-btn"
            disabled={currentPage <= 1}
            onClick={(): void => onPageChange(1)}
            title={t(TRANSLATION_KEYS.PAGINATION_FIRST_PAGE, 'First Page')}
          >
            <i className="fa-solid fa-angles-left" />
          </button>
          <button
            type="button"
            className="pg-btn"
            disabled={currentPage <= 1}
            onClick={(): void => onPageChange(currentPage - 1)}
            title={t(TRANSLATION_KEYS.PAGINATION_PREVIOUS_PAGE, 'Previous Page')}
          >
            <i className="fa-solid fa-chevron-left" />
          </button>

          {getPageNumbers().map((p, idx) =>
            typeof p === 'number' ? (
              <button
                key={idx}
                type="button"
                className={`pg-btn ${p === currentPage ? 'active' : ''}`}
                onClick={(): void => onPageChange(p)}
              >
                {p}
              </button>
            ) : (
              <span key={idx} className="pg-ellipsis">…</span>
            )
          )}

          <button
            type="button"
            className="pg-btn"
            disabled={currentPage >= totalPages}
            onClick={(): void => onPageChange(currentPage + 1)}
            title={t(TRANSLATION_KEYS.PAGINATION_NEXT_PAGE, 'Next Page')}
          >
            <i className="fa-solid fa-chevron-right" />
          </button>
          <button
            type="button"
            className="pg-btn"
            disabled={currentPage >= totalPages}
            onClick={(): void => onPageChange(totalPages)}
            title={t(TRANSLATION_KEYS.PAGINATION_LAST_PAGE, 'Last Page')}
          >
            <i className="fa-solid fa-angles-right" />
          </button>
        </div>
      )}
    </div>
  );
};

export default Pagination;
