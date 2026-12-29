import * as React from 'react';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { ICommentMention, ITicket, ITicketLogItem, ITicketCommentItem } from '../../interfaces/ITicket';
import {
  IStatusFilterConfig,
  IColumnDisplayConfig,
  IFormFieldMapping,
  ISpFieldOption,
  DEFAULT_STATUS_FILTERS,
  DEFAULT_COLUMNS_CONFIG,
  DEFAULT_NEW_FORM_FIELD_MAPPINGS,
  DEFAULT_EDIT_FORM_FIELD_MAPPINGS,
  DEFAULT_COMMENT_FORM_FIELD_MAPPINGS
} from '../../interfaces/IConfigModels';
import { CLASSIFICATION_CONFIG } from '../../constants/ClassificationConstants';
import { SharePointService } from '../../services/SharePoint/SharePointService';
import Sidebar from './Sidebar';
import TicketList from './TicketList';
import TicketDetailsDrawer from './TicketDetailsDrawer';
import NewTicketModal from './NewTicketModal';
import Toast from './Toast';
import FullScreenLoader from './FullScreenLoader';
import Pagination from './Pagination';
import ConfigurationPrompt from './ConfigurationPrompt';
import { SupportedLanguage, useTranslation } from '../../context/LanguageContext';
import { TRANSLATION_KEYS } from '../../constants/TranslationKeys';
import { getTicketWeekSearchTerms } from '../../utils/dateUtils';
import { IITicketListNames } from '../../constants/ListNames';

export interface IITicketAppProps {
  userDisplayName: string;
  userEmail?: string;
  spContext?: WebPartContext;
  selectedListTitle?: string;
  selectedListId?: string;
  webPartTitle?: string;
  statusColumnInternalName?: string;
  statusFiltersJson?: string;
  columnsJson?: string;
  pageSize?: number;
  enableSorting?: boolean;
  defaultSortColumn?: string;
  defaultSortAscending?: boolean;
  enablePagination?: boolean;
  classificationConfigJson?: string;
  classificationLanguageKeysJson?: string;
  commentsListTitle?: string;
  logoUrl?: string;
  newFormFieldMappingJson?: string;
  editFormFieldMappingJson?: string;
  commentsFormFieldMappingJson?: string;
  internalDiscussionGroupName?: string;
  internalCommentsListTitle?: string;
  managerGroupName?: string;
  onOpenPropertyPane?: () => void;
}

const ALL_TICKETS_FILTER_ID = 'allTickets';

function isSupportedLanguage(language: string): language is SupportedLanguage {
  return language === 'english' || language === 'hebrew' || language === 'spanish';
}

function isAllTicketsFilter(filter: IStatusFilterConfig): boolean {
  const normalize = (value: string | undefined): string => (value || '').replace(/[\s\-_]/g, '').toLowerCase();
  const id: string = normalize(filter.id);
  const displayName: string = normalize(filter.displayName);
  return id === 'all' || id === 'alltickets' || displayName === 'all' || displayName === 'alltickets';
}

/**
 * Main application coordinator. It retrieves tickets, enforces UI workflow
 * rules, and passes data-changing actions to the SharePoint service.
 */
export const ITicketApp: React.FC<IITicketAppProps> = ({
  userDisplayName,
  userEmail,
  spContext,
  selectedListTitle,
  selectedListId,
  webPartTitle = 'Service Tickets',
  statusColumnInternalName,
  statusFiltersJson,
  columnsJson,
  pageSize = 10,
  enableSorting = true,
  defaultSortColumn = 'id',
  defaultSortAscending = false,
  enablePagination = true,
  classificationConfigJson,
  classificationLanguageKeysJson,
  commentsListTitle,
  logoUrl,
  newFormFieldMappingJson,
  editFormFieldMappingJson,
  commentsFormFieldMappingJson,
  internalDiscussionGroupName = '',
  internalCommentsListTitle = IITicketListNames.InternalComments,
  managerGroupName = 'ITicket-Manager',
  onOpenPropertyPane
}: IITicketAppProps): React.ReactElement => {
  const { t, dir, language, setLanguage } = useTranslation();
  const [loading, setLoading] = React.useState<boolean>(true);
  const [refreshing, setRefreshing] = React.useState<boolean>(false);
  const [operationLabel, setOperationLabel] = React.useState<string>('');
  const [loadingLinkedTicket, setLoadingLinkedTicket] = React.useState<boolean>(false);
  const operationInProgressRef = React.useRef<boolean>(false);
  const isBusy: boolean = loading || loadingLinkedTicket || Boolean(operationLabel);

  const beginOperation = (label: string): void => {
    if (operationInProgressRef.current) throw new Error('Please wait for the current operation to finish.');
    operationInProgressRef.current = true;
    setOperationLabel(label);
  };

  const endOperation = (): void => {
    operationInProgressRef.current = false;
    setOperationLabel('');
  };

  const [tickets, setTickets] = React.useState<ITicket[]>([]);
  const [search, setSearch] = React.useState<string>('');
  const [activeFilterId, setActiveFilterId] = React.useState<string>('open');
  const [currentTicketId, setCurrentTicketId] = React.useState<number | undefined>(undefined);
  const [isModalOpen, setIsModalOpen] = React.useState<boolean>(false);
  const [isMobileSidebarOpen, setIsMobileSidebarOpen] = React.useState<boolean>(false);
  const [listFields, setListFields] = React.useState<ISpFieldOption[]>([]);
  const [siteGroups, setSiteGroups] = React.useState<string[]>([]);

  // Sorting state
  const [sortColumn, setSortColumn] = React.useState<string>(defaultSortColumn);
  const [sortAscending, setSortAscending] = React.useState<boolean>(defaultSortAscending);

  // Pagination state
  const [currentPage, setCurrentPage] = React.useState<number>(1);
  const [itemsPerPage, setItemsPerPage] = React.useState<number>(pageSize);

  const [currentUserRole, setCurrentUserRole] = React.useState<string>('');
  const [currentUserPhoto, setCurrentUserPhoto] = React.useState<string>('');
  const [currentUserGroups, setCurrentUserGroups] = React.useState<string[]>([]);
  const [isCurrentUserManager, setIsCurrentUserManager] = React.useState<boolean>(false);
  const [statusOptions, setStatusOptions] = React.useState<string[]>([
    'New',
    'In Progress',
    'Waiting',
    'Closed',
    'Rejected'
  ]);

  const [toastMsg, setToastMsg] = React.useState<string>('');
  const [toastVisible, setToastVisible] = React.useState<boolean>(false);

  const searchInputRef = React.useRef<HTMLInputElement>(null);
  const toastTimerRef = React.useRef<number | undefined>(undefined);
  const itemIdHandledRef = React.useRef<boolean>(false);

  // Sync itemsPerPage if pageSize prop updates
  React.useEffect(() => {
    if (pageSize) {
      setItemsPerPage(pageSize);
    }
  }, [pageSize]);

  // Keep table sorting aligned when Property Pane settings change at runtime.
  React.useEffect(() => {
    setSortColumn(defaultSortColumn);
    setSortAscending(defaultSortAscending);
  }, [defaultSortColumn, defaultSortAscending]);

  // Parse status filters configuration
  const statusFilters: IStatusFilterConfig[] = React.useMemo(() => {
    try {
      if (statusFiltersJson) {
        const parsed = JSON.parse(statusFiltersJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return parsed;
        }
      }
    } catch {
      // ignore
    }
    return DEFAULT_STATUS_FILTERS;
  }, [statusFiltersJson]);

  // A property-pane tab named "All Tickets" is treated as the privileged
  // all-status view. If it has not been configured yet, provide the same tab
  // in the UI without altering the saved property-pane configuration.
  const allTicketsFilter: IStatusFilterConfig = React.useMemo((): IStatusFilterConfig => {
    return statusFilters.find(isAllTicketsFilter) || {
      id: ALL_TICKETS_FILTER_ID,
      displayName: 'All Tickets',
      statusValues: [],
      icon: 'fa-list'
    };
  }, [statusFilters]);

  const standardStatusFilters: IStatusFilterConfig[] = React.useMemo(
    (): IStatusFilterConfig[] => statusFilters.filter((filter: IStatusFilterConfig): boolean => !isAllTicketsFilter(filter)),
    [statusFilters]
  );

  const isAdministrator: boolean = /admin/i.test(currentUserRole);
  const canViewAllTickets: boolean = isAdministrator || isCurrentUserManager;
  // "Internal IT Team Group" may list several groups separated by ";", "," or
  // new lines. Membership in any one of them grants access.
  const configuredInternalDiscussionGroups: string[] = React.useMemo(
    (): string[] => (internalDiscussionGroupName || '')
      .split(/[;,\r\n]+/)
      .map((name: string): string => name.trim().toLowerCase())
      .filter(Boolean),
    [internalDiscussionGroupName]
  );
  const canViewInternalDiscussion: boolean = configuredInternalDiscussionGroups.length > 0 &&
    currentUserGroups.some((group: string): boolean =>
      configuredInternalDiscussionGroups.indexOf(group.trim().toLowerCase()) !== -1
    );

  // A regular user must never remain on the privileged All Tickets view after
  // their membership or administrator role has been resolved. Their existing
  // status tabs remain available and filter only their own ticket data.
  React.useEffect((): void => {
    if (!canViewAllTickets && activeFilterId === allTicketsFilter.id) {
      setActiveFilterId('mine');
      setCurrentPage(1);
    }
  }, [canViewAllTickets, activeFilterId, allTicketsFilter.id]);

  // Parse columns configuration
  const columnsConfig: IColumnDisplayConfig[] = React.useMemo(() => {
    try {
      if (columnsJson) {
        const parsed = JSON.parse(columnsJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return parsed.sort((a, b) => a.order - b.order);
        }
      }
    } catch {
      // ignore
    }
    return DEFAULT_COLUMNS_CONFIG;
  }, [columnsJson]);

  // Parse classification cascade configuration
  // classificationConfigJson is keyed by language ('english' | 'hebrew' | 'spanish').
  // Use the selected language's rows, falling back to English, then to defaults.
  const classificationConfig = React.useMemo(() => {
    try {
      if (classificationConfigJson) {
        const parsed = JSON.parse(classificationConfigJson);
        if (typeof parsed === 'object' && parsed !== null) {
          const hasRows = (value: unknown): boolean =>
            typeof value === 'object' && value !== null && Object.keys(value).length > 0;
          if (hasRows(parsed[language])) return parsed[language];
          if (hasRows(parsed.english)) return parsed.english;
        }
      }
    } catch {
      // ignore
    }
    return CLASSIFICATION_CONFIG;
  }, [classificationConfigJson, language]);

  // Parse New Ticket form field -> list column mappings
  const newFormFieldMappings: IFormFieldMapping[] = React.useMemo(() => {
    try {
      if (newFormFieldMappingJson) {
        const parsed = JSON.parse(newFormFieldMappingJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return DEFAULT_NEW_FORM_FIELD_MAPPINGS.map((defaultMapping: IFormFieldMapping): IFormFieldMapping =>
            parsed.find((mapping: IFormFieldMapping): boolean => mapping.formFieldKey === defaultMapping.formFieldKey) || defaultMapping
          );
        }
      }
    } catch {
      // ignore
    }
    return DEFAULT_NEW_FORM_FIELD_MAPPINGS;
  }, [newFormFieldMappingJson]);

  const newFormFieldInternalNames: Record<string, string> = React.useMemo(() => {
    const map: Record<string, string> = {};
    newFormFieldMappings.forEach((m: IFormFieldMapping): void => {
      if (m.listColumnInternalName) {
        map[m.formFieldKey] = m.listColumnInternalName;
      }
    });
    return map;
  }, [newFormFieldMappings]);

  // Parse Edit Ticket form field -> list column mappings
  const editFormFieldMappings: IFormFieldMapping[] = React.useMemo(() => {
    try {
      if (editFormFieldMappingJson) {
        const parsed = JSON.parse(editFormFieldMappingJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return DEFAULT_EDIT_FORM_FIELD_MAPPINGS.map((defaultMapping: IFormFieldMapping): IFormFieldMapping =>
            parsed.find((mapping: IFormFieldMapping): boolean => mapping.formFieldKey === defaultMapping.formFieldKey) || defaultMapping
          );
        }
      }
    } catch {
      // ignore
    }
    return DEFAULT_EDIT_FORM_FIELD_MAPPINGS;
  }, [editFormFieldMappingJson]);

  const editFormFieldInternalNames: Record<string, string> = React.useMemo(() => {
    const map: Record<string, string> = {};
    editFormFieldMappings.forEach((m: IFormFieldMapping): void => {
      if (m.listColumnInternalName) {
        map[m.formFieldKey] = m.listColumnInternalName;
      }
    });
    return map;
  }, [editFormFieldMappings]);

  // Parse Comments form field -> list column mappings
  const commentsFormFieldMappings: IFormFieldMapping[] = React.useMemo(() => {
    try {
      if (commentsFormFieldMappingJson) {
        const parsed = JSON.parse(commentsFormFieldMappingJson);
        if (Array.isArray(parsed) && parsed.length > 0) {
          return parsed.filter((mapping: IFormFieldMapping): boolean => mapping.formFieldKey !== 'commentedDate');
        }
      }
    } catch {
      // ignore
    }
    return DEFAULT_COMMENT_FORM_FIELD_MAPPINGS;
  }, [commentsFormFieldMappingJson]);

  const commentsFormFieldInternalNames: Record<string, string> = React.useMemo(() => {
    const map: Record<string, string> = {};
    commentsFormFieldMappings.forEach((m: IFormFieldMapping): void => {
      if (m.listColumnInternalName) {
        map[m.formFieldKey] = m.listColumnInternalName;
      }
    });
    return map;
  }, [commentsFormFieldMappings]);

  const spService: SharePointService = React.useMemo(
    (): SharePointService => new SharePointService(spContext),
    [spContext]
  );

  React.useEffect(() => {
    let mounted: boolean = true;
    spService.getSiteGroups()
      .then((groups: Array<{ id: number; title: string }>): void => {
        if (mounted) setSiteGroups(groups.map((group: { id: number; title: string }): string => group.title));
      })
      .catch((e: unknown): void => {
        console.warn('Could not load SharePoint groups', e);
        if (mounted) setSiteGroups([]);
      });
    return (): void => {
      mounted = false;
    };
  }, [spService]);

  React.useEffect(() => {
    let mounted: boolean = true;
    setIsCurrentUserManager(false);
    spService.getCurrentUserGroups()
      .then((groups: string[]): void => {
        if (!mounted) return;
        setCurrentUserGroups(groups);
        const isMember: boolean = Boolean(managerGroupName) && groups.some(
          (g: string): boolean => g.trim().toLowerCase() === managerGroupName.trim().toLowerCase()
        );
        setIsCurrentUserManager(isMember);
      })
      .catch((): void => {
        if (mounted) {
          setCurrentUserGroups([]);
          setIsCurrentUserManager(false);
        }
      });

    return (): void => {
      mounted = false;
    };
  }, [spService, managerGroupName]);

  const showToast = React.useCallback((msg: string): void => {
    setToastMsg(msg);
    setToastVisible(true);
    if (toastTimerRef.current) {
      window.clearTimeout(toastTimerRef.current);
    }
    toastTimerRef.current = window.setTimeout((): void => {
      setToastVisible(false);
    }, 5000);
  }, []);

  /** Re-reads tickets from SharePoint when the user requests the latest dashboard data. */
  const handleRefreshTickets = React.useCallback(async (): Promise<void> => {
    if (refreshing) return;

    setRefreshing(true);
    try {
      const targetList: string = selectedListTitle || selectedListId || '';
      const refreshedTickets: ITicket[] = await spService.getTickets(
        targetList,
        statusColumnInternalName,
        columnsConfig.filter((column: IColumnDisplayConfig): boolean => column.visible !== false).map((column: IColumnDisplayConfig): string => column.internalName),
        editFormFieldInternalNames
      );
      setTickets(refreshedTickets);
      showToast(t(TRANSLATION_KEYS.APP_TOAST_TICKETS_REFRESHED, 'Tickets refreshed successfully.'));
    } catch (error) {
      // Keep the currently displayed tickets if a refresh cannot complete.
      console.error('Failed to refresh tickets', error);
    } finally {
      setRefreshing(false);
    }
  }, [refreshing, selectedListTitle, selectedListId, spService, statusColumnInternalName, columnsConfig, editFormFieldInternalNames, showToast, t]);

  // Fetch initial tickets, choices and current user info
  React.useEffect(() => {
    let mounted: boolean = true;
    setLoading(true);

    spService
      .getCurrentUserInfo(userDisplayName, userEmail)
      .then((info): void => {
        if (mounted) {
          setCurrentUserRole(info.role);
          setCurrentUserPhoto(info.photoUrl);
        }
      })
      .catch((e): void => {
        console.warn('Could not fetch user info', e);
      });

    const targetList: string = selectedListTitle || selectedListId || '';
    spService
      .getTickets(
        targetList,
        statusColumnInternalName,
        columnsConfig.filter((column: IColumnDisplayConfig): boolean => column.visible !== false).map((column: IColumnDisplayConfig): string => column.internalName),
        editFormFieldInternalNames
      )
      .then((data: ITicket[]): void => {
        if (mounted) {
          setTickets(data);
          setLoading(false);
        }
      })
      .catch((e): void => {
        console.error('Failed to load tickets', e);
        if (mounted) {
          setTickets([]);
          setLoading(false);
        }
      });

    spService
      .getStatusChoices(targetList, statusColumnInternalName)
      .then((choices: string[]): void => {
        if (mounted && choices && choices.length > 0) {
          setStatusOptions(choices);
        }
      })
      .catch((e): void => {
        console.warn('Could not load status choices', e);
      });

    spService
      .getListFields(targetList)
      .then((fields: ISpFieldOption[]): void => {
        if (mounted) {
          setListFields(fields);
        }
      })
      .catch((e): void => {
        console.warn('Could not load list field metadata', e);
      });

    return (): void => {
      mounted = false;
    };
  }, [spService, userDisplayName, userEmail, selectedListTitle, selectedListId, statusColumnInternalName, columnsJson, editFormFieldMappingJson, canViewAllTickets]);

  // A deep link such as ?ItemID=42 opens that list item directly, even when it
  // falls outside the dashboard's first page/query result.
  React.useEffect(() => {
    if (itemIdHandledRef.current || typeof window === 'undefined') return;
    const rawItemId: string | null = new URLSearchParams(window.location.search).get('ItemID');
    if (!rawItemId) return;
    const itemId: number = Number(rawItemId);
    const targetList: string = selectedListTitle || selectedListId || '';
    if (!targetList || !Number.isInteger(itemId) || itemId <= 0) {
      itemIdHandledRef.current = true;
      if (rawItemId) showToast('The ItemID in the URL is invalid');
      return;
    }
    itemIdHandledRef.current = true;
    setLoadingLinkedTicket(true);
    spService.getTicketById(itemId, targetList, statusColumnInternalName,
      columnsConfig.filter((column: IColumnDisplayConfig): boolean => column.visible !== false).map((column: IColumnDisplayConfig): string => column.internalName),
      editFormFieldInternalNames)
      .then((linkedTicket: ITicket | undefined): void => {
        if (!linkedTicket) {
          showToast(`Ticket #${itemId} was not found or is not accessible`);
          return;
        }

        // Check if current user has permission to view this ticket
        const currentName: string = userDisplayName.trim().toLowerCase();
        const currentEmail: string = (userEmail || '').trim().toLowerCase();
        const reqName: string = (linkedTicket.requester || '').trim().toLowerCase();
        const reqEmail: string = (linkedTicket.requesterEmail || '').trim().toLowerCase();
        const assigneeName: string = (linkedTicket.treatedBy || '').trim().toLowerCase();
        const assigneeEmail: string = (linkedTicket.treatedByEmail || '').trim().toLowerCase();
        const teamName: string = (linkedTicket.assignedTeam || '').trim().toLowerCase();
        const userGroupsNormalized: string[] = currentUserGroups.map((group: string): string => group.trim().toLowerCase());
        const isAllowed: boolean = canViewAllTickets ||
          (Boolean(reqName) && reqName === currentName) ||
          (Boolean(currentEmail) && Boolean(reqEmail) && reqEmail === currentEmail) ||
          (Boolean(assigneeName) && (assigneeName === currentName || Boolean(currentEmail) && assigneeName === currentEmail)) ||
          (Boolean(currentEmail) && Boolean(assigneeEmail) && assigneeEmail === currentEmail) ||
          (Boolean(teamName) && userGroupsNormalized.indexOf(teamName) !== -1);

        if (!isAllowed) {
          showToast(`Ticket #${itemId} is not accessible`);
          return;
        }

        setTickets((previous: ITicket[]): ITicket[] => previous.some((ticket: ITicket): boolean => ticket.id === itemId)
          ? previous.map((ticket: ITicket): ITicket => ticket.id === itemId ? linkedTicket : ticket)
          : [linkedTicket, ...previous]);
        setCurrentTicketId(itemId);
      })
      .catch((): void => showToast(`Unable to open ticket #${itemId}`))
      .then(
        (): void => setLoadingLinkedTicket(false),
        (): void => setLoadingLinkedTicket(false)
      );
  }, [spService, selectedListTitle, selectedListId, statusColumnInternalName, columnsConfig, editFormFieldInternalNames, showToast, canViewAllTickets, userDisplayName, userEmail, currentUserGroups]);

  // Global keyboard shortcuts: "/" for search, "Escape" to close drawer/modal
  React.useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent): void => {
      if (isBusy || e.defaultPrevented) return;
      if (e.key === '/') {
        const active: Element | null = document.activeElement;
        const isInput: boolean =
          active !== null &&
          (active.tagName === 'INPUT' || active.tagName === 'TEXTAREA' || active.tagName === 'SELECT');
        if (!isInput) {
          e.preventDefault();
          searchInputRef.current?.focus();
        }
      } else if (e.key === 'Escape') {
        setCurrentTicketId(undefined);
        setIsModalOpen(false);
        setIsMobileSidebarOpen(false);
      }
    };

    window.addEventListener('keydown', handleKeyDown);
    return (): void => {
      window.removeEventListener('keydown', handleKeyDown);
    };
  }, [isBusy]);

  // Helper to check if ticket status matches a list of status values (normalizing spaces, hyphens, and case)
  const matchesStatusValues = React.useCallback(
    (ticketStatus: string = '', values: string[]): boolean => {
      const clean = ticketStatus.trim().toLowerCase().replace(/[\s\-_]/g, '');
      return values.some((v: string): boolean => {
        const cleanV = v.trim().toLowerCase().replace(/[\s\-_]/g, '');
        return cleanV === clean || v.trim().toLowerCase() === ticketStatus.trim().toLowerCase();
      });
    },
    []
  );

  const normalizeSearchText = React.useCallback((value: string): string => {
    return value.trim().toLowerCase().replace(/[\s\-_]/g, '');
  }, []);

  const isMyTicket = React.useCallback((ticket: ITicket): boolean => {
    const currentName: string = userDisplayName.trim().toLowerCase();
    const currentEmail: string = (userEmail || '').trim().toLowerCase();
    const requesterName: string = (ticket.requester || '').trim().toLowerCase();
    const requesterEmail: string = (ticket.requesterEmail || '').trim().toLowerCase();
    if ((Boolean(requesterName) && requesterName === currentName) ||
        (Boolean(currentEmail) && Boolean(requesterEmail) && requesterEmail === currentEmail)) {
      return true;
    }

    const assigneeName: string = (ticket.treatedBy || '').trim().toLowerCase();
    const assigneeEmail: string = (ticket.treatedByEmail || '').trim().toLowerCase();
    if ((Boolean(assigneeName) && (assigneeName === currentName || Boolean(currentEmail) && assigneeName === currentEmail)) ||
        (Boolean(currentEmail) && Boolean(assigneeEmail) && assigneeEmail === currentEmail)) {
      return true;
    }

    const assignedTeamName: string = (ticket.assignedTeam || '').trim().toLowerCase();
    return Boolean(assignedTeamName && currentUserGroups.some(
      (group: string): boolean => group.trim().toLowerCase() === assignedTeamName
    ));
  }, [userDisplayName, userEmail, currentUserGroups]);

  // Base tickets accessible to the current user. Administrators and configured
  // manager-group members can access every ticket; regular users can access
  // tickets they requested, own directly, or receive through their team.
  const accessibleTickets: ITicket[] = React.useMemo((): ITicket[] => {
    if (canViewAllTickets) {
      return tickets;
    }

    return tickets.filter(isMyTicket);
  }, [tickets, canViewAllTickets, isMyTicket]);

  // Compute status tab counts dynamically
  const statusCounts: Record<string, number> = React.useMemo(() => {
    const counts: Record<string, number> = {};
    for (const filter of standardStatusFilters) {
      counts[filter.id] = accessibleTickets.filter((t: ITicket): boolean =>
        matchesStatusValues(t.status, filter.statusValues)
      ).length;
    }
    return counts;
  }, [accessibleTickets, standardStatusFilters, matchesStatusValues]);

  const countMine: number = React.useMemo(
    (): number => accessibleTickets.filter(isMyTicket).length,
    [accessibleTickets, isMyTicket]
  );

  const openTicketsCount: number = React.useMemo((): number => {
    return accessibleTickets.filter((t: ITicket): boolean => t.status !== 'Closed' && t.status !== 'Rejected').length;
  }, [accessibleTickets]);

  // Handle filter changes (and reset pagination)
  const handleFilterChange = (filterId: string): void => {
    setActiveFilterId(filterId);
    setCurrentPage(1);
  };

  const handleSearchChange = (val: string): void => {
    setSearch(val);
    setCurrentPage(1);
  };

  // Filtered tickets
  const filteredTickets: ITicket[] = React.useMemo((): ITicket[] => {
    return accessibleTickets.filter((ticket: ITicket): boolean => {
      let matchFilter: boolean = true;

      if (activeFilterId === 'mine') {
        matchFilter = isMyTicket(ticket);
      } else if (activeFilterId === allTicketsFilter.id && canViewAllTickets) {
        matchFilter = true;
      } else {
        const activeFilter = standardStatusFilters.find((f) => f.id === activeFilterId);
        if (activeFilter) {
          matchFilter = matchesStatusValues(ticket.status, activeFilter.statusValues);
        }
      }

      const q: string = search.trim().toLowerCase();
      const compactQ: string = normalizeSearchText(search);
      const weekPrefix: string = t(TRANSLATION_KEYS.ROW_WEEK, 'Week');
      const weekTerms: string[] = getTicketWeekSearchTerms(ticket, weekPrefix);
      const searchableText: string = `${ticket.title} ${ticket.requester || ''} ${ticket.id} ${ticket.treatedBy || ''} ${ticket.category || ''} ${ticket.platform || ''} ${ticket.assignedTeam || ''} ${ticket.status || ''} ${weekTerms.join(' ')}`;
      const lowerSearchableText: string = searchableText.toLowerCase();
      const compactSearchableText: string = normalizeSearchText(searchableText);
      const matchSearch: boolean = !q ||
        lowerSearchableText.indexOf(q) !== -1 ||
        Boolean(compactQ && compactSearchableText.indexOf(compactQ) !== -1);

      return matchFilter && matchSearch;
    });
  }, [accessibleTickets, activeFilterId, search, allTicketsFilter.id, canViewAllTickets, standardStatusFilters, matchesStatusValues, normalizeSearchText, isMyTicket, t]);

  // Sorted tickets
  const sortedTickets: ITicket[] = React.useMemo((): ITicket[] => {
    if (!enableSorting || !sortColumn) {
      return filteredTickets;
    }

    return [...filteredTickets].sort((a: ITicket, b: ITicket): number => {
      let valA: unknown = (a as unknown as Record<string, unknown>)[sortColumn];
      let valB: unknown = (b as unknown as Record<string, unknown>)[sortColumn];

      if (valA === undefined || valA === null) valA = '';
      if (valB === undefined || valB === null) valB = '';

      if (typeof valA === 'number' && typeof valB === 'number') {
        return sortAscending ? valA - valB : valB - valA;
      }

      if (typeof valA === 'boolean' && typeof valB === 'boolean') {
        return sortAscending ? (valA === valB ? 0 : valA ? 1 : -1) : (valA === valB ? 0 : valA ? -1 : 1);
      }

      const strA = String(valA).toLowerCase();
      const strB = String(valB).toLowerCase();

      if (strA < strB) return sortAscending ? -1 : 1;
      if (strA > strB) return sortAscending ? 1 : -1;
      return 0;
    });
  }, [filteredTickets, enableSorting, sortColumn, sortAscending]);

  // Paginated tickets
  const paginatedTickets: ITicket[] = React.useMemo((): ITicket[] => {
    if (!enablePagination) {
      return sortedTickets;
    }
    const start = (currentPage - 1) * itemsPerPage;
    return sortedTickets.slice(start, start + itemsPerPage);
  }, [sortedTickets, enablePagination, currentPage, itemsPerPage]);

  const handleSortChange = (columnName: string): void => {
    if (sortColumn === columnName) {
      setSortAscending((prev: boolean): boolean => !prev);
    } else {
      setSortColumn(columnName);
      setSortAscending(true);
    }
  };

  const nextId: number = React.useMemo((): number => {
    if (tickets.length === 0) return 3279;
    const max: number = Math.max(...tickets.map((t: ITicket): number => t.id));
    return max + 1;
  }, [tickets]);

  const currentTicket: ITicket | undefined = React.useMemo((): ITicket | undefined => {
    if (currentTicketId === undefined) return undefined;
    return tickets.find((t: ITicket): boolean => t.id === currentTicketId);
  }, [tickets, currentTicketId]);

  // Handlers
  /** Selects a ticket so the details drawer can retrieve and display it. */
  const handleOpenDrawer = (id: number): void => {
    setCurrentTicketId(id);
  };

  const handleCloseDrawer = (): void => {
    setCurrentTicketId(undefined);
  };

  /** Saves edits made in the details drawer and updates the matching dashboard ticket. */
  const handleSaveDrawer = async (
    updated: ITicket,
    newLogs: ITicketLogItem[],
    newFiles: File[] = [],
    removedFiles: string[] = []
  ): Promise<void> => {
    const previousTicket: ITicket | undefined = tickets.find((ticket: ITicket): boolean => ticket.id === updated.id);
    const targetList = selectedListTitle || selectedListId;
    beginOperation(t('Saving ticket...'));
    try {
      const latest: ITicket | undefined = await spService.getTicketById(updated.id, targetList, statusColumnInternalName, [], editFormFieldInternalNames);
      if (!latest) throw new Error('The ticket no longer exists or is inaccessible.');
      const normalizedStatus: string = (latest.status || '').replace(/[\s\-_]/g, '').toLowerCase();
      const isFinalStatus: boolean = normalizedStatus === 'completed' || normalizedStatus === 'closed';
      const isAssignee: boolean = Boolean(latest.treatedBy) && (latest.treatedBy || '').trim().toLowerCase() === userDisplayName.trim().toLowerCase();
      const isTeamMember: boolean = Boolean(latest.assignedTeam) &&
        await spService.isCurrentUserMemberOfGroup(latest.assignedTeam || '');
      const canManageTicket: boolean = isCurrentUserManager || isTeamMember;
      const currentName: string = userDisplayName.trim().toLowerCase();
      const currentEmail: string = (userEmail || '').trim().toLowerCase();
      const isRequester: boolean = (latest.requester || '').trim().toLowerCase() === currentName ||
        Boolean(currentEmail && (latest.requesterEmail || '').trim().toLowerCase() === currentEmail);
      const canManageCompletedTicket: boolean = normalizedStatus === 'completed' && isRequester;
      const canUseQuickActions: boolean = canManageTicket || canManageCompletedTicket || isAssignee;
      const hasAttachmentChanges: boolean = newFiles.length > 0 || removedFiles.length > 0;
      const isRequesterAttachmentOnly: boolean = isRequester && hasAttachmentChanges && !isAssignee;
      const requestedStatus: string = (updated.status || '').replace(/[\s\-_]/g, '').toLowerCase();
      // A ticket may be updated from a drawer that was opened before another
      // action completed. Never let that stale state move an owned ticket back
      // to New/Draft/Open; only a newly-created ticket may begin in New.
      const isStaleResetToNew: boolean = normalizedStatus === 'inprogress' &&
        (requestedStatus === 'new' || requestedStatus === 'draft' || requestedStatus === 'open');
      const effectiveStatus: string = isStaleResetToNew ? (latest.status || 'New') : (updated.status || latest.status || 'New');
      const effectiveRequestedStatus: string = (effectiveStatus || '').replace(/[\s\-_]/g, '').toLowerCase();
      const isReopeningFinalTicket: boolean = isFinalStatus && requestedStatus === 'inprogress';
      if (isFinalStatus && !isReopeningFinalTicket && !(isRequester && hasAttachmentChanges)) {
        throw new Error('Completed and Closed tickets are read-only.');
      }
      if (!isAssignee && !canUseQuickActions && !(isRequester && hasAttachmentChanges)) {
        throw new Error('Only the assignee, selected Team members, or managers can update this ticket.');
      }

      // Assignees may edit the fault description. Team members and managers may
      // persist the owner/status changes exposed by the quick-action buttons.
      const updatePatch: Partial<ITicket> = {
        ...(isAssignee ? { faultDescription: updated.faultDescription } : {}),
        ...(!isRequesterAttachmentOnly && canUseQuickActions && updated.treatedBy !== latest.treatedBy ? { treatedBy: updated.treatedBy } : {}),
        ...(!isRequesterAttachmentOnly && (canUseQuickActions || isAssignee) && effectiveStatus !== latest.status ? {
          status: effectiveStatus,
          ...(isReopeningFinalTicket ? {
            reopenedDate: updated.reopenedDate || new Date().toISOString(),
            returnToInProgress: updated.returnToInProgress === true
          } : {})
        } : {}),
        ...(!isRequesterAttachmentOnly && effectiveRequestedStatus === 'completed' && updated.completedDate ? { completedDate: updated.completedDate } : {}),
        ...(!isRequesterAttachmentOnly && effectiveRequestedStatus === 'closed' && updated.closedDate ? { closedDate: updated.closedDate } : {})
      };
      const savedAssignee: string = String(updatePatch.treatedBy || '').trim().toLowerCase();
      const assignedToCurrentUser: boolean = Boolean(savedAssignee) &&
        (savedAssignee === userDisplayName.trim().toLowerCase() ||
          Boolean(userEmail && savedAssignee === userEmail.trim().toLowerCase()));
      const optimisticTicket: ITicket = { ...latest, ...updatePatch };
      setTickets((prev: ITicket[]): ITicket[] => prev.map((t: ITicket): ITicket => t.id === updated.id ? optimisticTicket : t));
      if (Object.keys(updatePatch).length > 0) {
        await spService.updateTicket(updated.id, updatePatch, targetList, editFormFieldInternalNames);
      }

      if (newFiles.length > 0) {
        await spService.uploadAttachments(updated.id, newFiles, targetList);
      }
      for (const fileName of removedFiles) {
        await spService.deleteAttachment(updated.id, fileName, targetList);
      }

      // Re-fetch the updated ticket so the drawer and list reflect SharePoint.
      const reloaded: ITicket | undefined = await spService.getTicketById(
        updated.id,
        targetList,
        statusColumnInternalName,
        columnsConfig.filter((column: IColumnDisplayConfig): boolean => column.visible !== false).map((column: IColumnDisplayConfig): string => column.internalName),
        editFormFieldInternalNames
      );
      if (reloaded) {
        setTickets((prev: ITicket[]): ITicket[] =>
          prev.map((t: ITicket): ITicket => (t.id === updated.id ? reloaded : t))
        );
      }
      showToast(hasAttachmentChanges
          ? (removedFiles.length > 0 && newFiles.length === 0
            ? 'Attachment deleted successfully'
            : 'Attachments uploaded successfully')
          : assignedToCurrentUser
          ? `Ticket assigned to you and moved to ${updatePatch.status || updated.status || 'In Progress'}`
          : 'Fault Description saved successfully');
    } catch (e) {
      console.error('Error saving ticket updates', e);
      if (previousTicket) {
        setTickets((prev: ITicket[]): ITicket[] =>
          prev.map((ticket: ITicket): ITicket => ticket.id === updated.id ? previousTicket : ticket)
        );
      }
      const message: string = e instanceof Error ? e.message : 'Unknown SharePoint error';
      showToast(`Failed to save ticket changes: ${message}`);
      throw e;
    } finally {
      endOperation();
    }
  };

  /** Persists a requester-visible comment and refreshes the selected ticket discussion. */
  const handleAddComment = async (
    ticketId: number,
    commentText: string,
    mentionedUsers: ICommentMention[] = []
  ): Promise<ITicketCommentItem | void> => {
    beginOperation(t('Sending comment...'));
    try {
      const targetList: string | undefined = selectedListTitle || selectedListId;
      const latest: ITicket | undefined = await spService.getTicketById(ticketId, targetList, statusColumnInternalName, [], editFormFieldInternalNames);
      if (!latest) throw new Error('The ticket no longer exists or is inaccessible.');
      const currentName: string = userDisplayName.trim().toLowerCase();
      const currentEmail: string = (userEmail || '').trim().toLowerCase();
      const isRequester: boolean = (latest.requester || '').trim().toLowerCase() === currentName ||
        Boolean(currentEmail && (latest.requesterEmail || '').trim().toLowerCase() === currentEmail);
      const isAssignee: boolean = Boolean(latest.treatedBy) && latest.treatedBy!.trim().toLowerCase() === currentName;
      if (!isRequester && !isAssignee) {
        throw new Error('Only the requester or assignee can add to the discussion.');
      }
      const added = await spService.addComment(
        ticketId,
        commentText,
        userDisplayName,
        commentsListTitle,
        commentsFormFieldInternalNames,
        mentionedUsers
      );
      if (added) {
        setTickets((prev: ITicket[]): ITicket[] =>
          prev.map((t: ITicket): ITicket => {
            if (t.id === ticketId) {
              const comments = t.comments ? [...t.comments] : [];
              comments.push(added);
              return { ...t, comments };
            }
            return t;
          })
        );
        return added;
      }
    } catch (e) {
      console.error('Error sending comment', e);
      throw e;
    } finally {
      endOperation();
    }
  };

  /** Persists an IT-only comment when the user's group and list permissions allow it. */
  const handleAddInternalComment = async (
    ticketId: number,
    commentText: string,
    mentionedUsers: ICommentMention[] = []
  ): Promise<ITicketCommentItem | void> => {
    beginOperation(t('Sending internal comment...'));
    try {
      if (configuredInternalDiscussionGroups.length === 0 ||
        !(await spService.isCurrentUserMemberOfGroup(configuredInternalDiscussionGroups))) {
        throw new Error('Only members of the configured IT group can add internal comments.');
      }

      const targetList: string | undefined = selectedListTitle || selectedListId;
      const latest: ITicket | undefined = await spService.getTicketById(
        ticketId,
        targetList,
        statusColumnInternalName,
        [],
        editFormFieldInternalNames
      );
      if (!latest) throw new Error('The ticket no longer exists or is inaccessible.');

      return await spService.addComment(
        ticketId,
        commentText,
        userDisplayName,
        internalCommentsListTitle,
        commentsFormFieldInternalNames,
        mentionedUsers,
        true
      );
    } catch (e) {
      console.error('Error sending internal comment', e);
      throw e;
    } finally {
      endOperation();
    }
  };

  /** Validates reassignment rules, then saves the new assignee and Re-Assign status. */
  const handleReassign = async (ticketId: number, selectedUser: string, selectedUserEmail?: string): Promise<void> => {
    const targetList: string | undefined = selectedListTitle || selectedListId;
    beginOperation(t('Reassigning ticket...'));
    try {
      const loadedTicket: ITicket | undefined = tickets.find((ticket: ITicket): boolean => ticket.id === ticketId);
      const latest: ITicket | undefined = await spService.getTicketById(ticketId, targetList, statusColumnInternalName, [], editFormFieldInternalNames);
      if (!latest) throw new Error('The ticket no longer exists or is inaccessible.');
      const latestStatus: string = (latest.status || '').replace(/[\s\-_]/g, '').toLowerCase();
      const inProgress: boolean = latestStatus === 'inprogress';
      const isAssignee: boolean = Boolean(latest.treatedBy) && latest.treatedBy!.trim().toLowerCase() === userDisplayName.trim().toLowerCase();
      const isTeamMember: boolean = Boolean(latest.assignedTeam) &&
        await spService.isCurrentUserMemberOfGroup(latest.assignedTeam || '');
      const currentName: string = userDisplayName.trim().toLowerCase();
      const currentEmail: string = (userEmail || '').trim().toLowerCase();
      const requesterNames: string[] = [latest.requester, loadedTicket?.requester]
        .filter((value: string | undefined): value is string => Boolean(value))
        .map((value: string): string => value.trim().toLowerCase());
      const requesterEmails: string[] = [latest.requesterEmail, loadedTicket?.requesterEmail]
        .filter((value: string | undefined): value is string => Boolean(value))
        .map((value: string): string => value.trim().toLowerCase());
      const isRequester: boolean = requesterNames.indexOf(currentName) !== -1 ||
        Boolean(currentEmail && requesterEmails.indexOf(currentEmail) !== -1);
      const canReassignCompletedTicket: boolean = latestStatus === 'completed' && isRequester;
      if (latestStatus === 'closed' || (latestStatus === 'completed' && !canReassignCompletedTicket)) {
        throw new Error('Completed and Closed tickets are read-only.');
      }
      if (inProgress && !isAssignee && !isCurrentUserManager && !isTeamMember) {
        throw new Error('Only the assignee, selected Team members, or managers can reassign an In Progress ticket.');
      }
      const reassigned: Partial<ITicket> = {
        treatedBy: selectedUser,
        treatedByEmail: selectedUserEmail,
        reAssign: true,
        reAssignDate: new Date().toISOString(),
        // status: latestStatus === 'reassign' ? 'In Progress' : latest.status || 'In Progress'
        status: 'Re-Assign'
      };
      await spService.updateTicket(ticketId, reassigned, targetList, editFormFieldInternalNames);
      setTickets((previous: ITicket[]): ITicket[] => previous.map((ticket: ITicket): ITicket =>
        ticket.id === ticketId ? { ...ticket, ...reassigned } : ticket));
      showToast(`Ticket #${ticketId} reassigned to ${selectedUser}`);
    } catch (e) {
      const message: string = e instanceof Error ? e.message : 'Unknown SharePoint error';
      showToast(`Failed to reassign ticket: ${message}`);
      throw e;
    } finally {
      endOperation();
    }
  };

  /** Saves a changed classification and the team automatically routed from it. */
  const handleReclassifyTicket = async (
    ticketId: number,
    newRequestType: string,
    newCategory: string,
    newPlatform: string,
    newTeam: string
  ): Promise<void> => {
    const targetList: string | undefined = selectedListTitle || selectedListId;
    beginOperation(t('Reclassifying & rerouting request...'));
    try {
      const latest: ITicket | undefined = await spService.getTicketById(ticketId, targetList, statusColumnInternalName, [], editFormFieldInternalNames);
      if (!latest) throw new Error('The ticket no longer exists or is inaccessible.');

      const patch: Partial<ITicket> = {
        requestType: newRequestType,
        category: newCategory,
        platform: newPlatform,
        assignedTeam: newTeam,
        reClassify: true
      };

      await spService.updateTicket(ticketId, patch, targetList, editFormFieldInternalNames);

      const reloaded: ITicket | undefined = await spService.getTicketById(
        ticketId,
        targetList,
        statusColumnInternalName,
        columnsConfig.filter((column: IColumnDisplayConfig): boolean => column.visible !== false).map((column: IColumnDisplayConfig): string => column.internalName),
        editFormFieldInternalNames
      );

      if (reloaded) {
        setTickets((prev: ITicket[]): ITicket[] =>
          prev.map((tItem: ITicket): ITicket => (tItem.id === ticketId ? reloaded : tItem))
        );
      } else {
        setTickets((prev: ITicket[]): ITicket[] =>
          prev.map((tItem: ITicket): ITicket => (tItem.id === ticketId ? { ...tItem, ...patch } : tItem))
        );
      }

      showToast(t(`Request successfully reclassified and rerouted to ${newTeam}`, `Request successfully reclassified and rerouted to ${newTeam}`));
    } catch (e) {
      console.error('Error reclassifying ticket:', e);
      const message: string = e instanceof Error ? e.message : 'Unknown SharePoint error';
      showToast(`Failed to reclassify request: ${message}`);
      throw e;
    } finally {
      endOperation();
    }
  };

  /** Creates a ticket, uploads its files, then reloads the dashboard data. */
  const handleSubmitNewTicket = async (ticketData: Partial<ITicket>, files: File[]): Promise<void> => {
    const targetList = selectedListTitle || selectedListId;
    beginOperation(t('Creating ticket...'));
    try {
      const createFieldMappings: Record<string, string> = { ...newFormFieldInternalNames };
      const configuredNewTeamField: string | undefined = createFieldMappings.team;
      let hasExplicitNewTeamMapping: boolean = false;
      try {
        const savedMappings: unknown = newFormFieldMappingJson ? JSON.parse(newFormFieldMappingJson) : [];
        hasExplicitNewTeamMapping = Array.isArray(savedMappings) && savedMappings.some(
          (mapping: IFormFieldMapping): boolean => mapping.formFieldKey === 'team' && Boolean(mapping.listColumnInternalName)
        );
      } catch {
        hasExplicitNewTeamMapping = false;
      }
      const newTeamFieldExists: boolean = Boolean(configuredNewTeamField && listFields.some(
        (field: ISpFieldOption): boolean => field.key.toLowerCase() === configuredNewTeamField.toLowerCase()
      ));
      if ((!hasExplicitNewTeamMapping || !newTeamFieldExists) && editFormFieldInternalNames.team) {
        createFieldMappings.team = editFormFieldInternalNames.team;
      }
      const created: ITicket = await spService.createTicket(
        {
          ...ticketData,
          language,
          requester: userDisplayName,
          requesterEmail: spContext?.pageContext?.user?.email || ''
        },
        targetList,
        createFieldMappings
      );

      if (files && files.length > 0) {
        await spService.uploadAttachments(created.id, files, targetList);
      }

      // Re-fetch the full ticket list — the exact same call the initial page
      // load uses — instead of splicing a single getTicketById() lookup into
      // local state. A single-item lookup can come back with fields the list
      // query wouldn't miss (e.g. person/lookup columns that need different
      // $expand handling), which was silently keeping the new ticket out of
      // every tab until a real page refresh ran this same list query. Reusing
      // the proven-correct list query keeps the two perfectly in sync.
      const refreshedTickets: ITicket[] = await spService.getTickets(
        targetList,
        statusColumnInternalName,
        columnsConfig.filter((column: IColumnDisplayConfig): boolean => column.visible !== false).map((column: IColumnDisplayConfig): string => column.internalName),
        editFormFieldInternalNames
      );

      const refetchedTicket: ITicket | undefined = refreshedTickets.find((ticket: ITicket): boolean => ticket.id === created.id);
      const newTicket: ITicket = refetchedTicket ? {
        ...refetchedTicket,
        files: refetchedTicket.files && refetchedTicket.files.length > 0 ? refetchedTicket.files : files.map((f: File): string => f.name)
      } : {
        ...created,
        files: files.map((f: File): string => f.name)
      };

      if (refreshedTickets.length > 0) {
        setTickets(refetchedTicket ? refreshedTickets : [newTicket, ...refreshedTickets]);
      } else {
        // The refetch itself failed (e.g. a transient network error) — fall
        // back to splicing in just the new ticket so it isn't lost entirely.
        setTickets((prev: ITicket[]): ITicket[] => [newTicket, ...prev]);
      }

      // Jump back to page 1 so the newly created ticket (always sorted/prepended
      // to the front of the list) is actually visible instead of landing on
      // whatever page the user happened to be viewing.
      setCurrentPage(1);
      // The ticket is added to state above, but it will still be invisible if the
      // currently active status tab (e.g. "Closed") doesn't include the new
      // ticket's status, or if a leftover search term filters it out. Switch to
      // whichever tab actually matches it (falling back to "My Tickets", which is
      // always guaranteed to include something the current user just created) and
      // clear the search box so the new row is never hidden behind stale filters.
      if (activeFilterId !== allTicketsFilter.id && !matchesStatusValues(newTicket.status, standardStatusFilters.find((f: IStatusFilterConfig): boolean => f.id === activeFilterId)?.statusValues || [])) {
        const matchingFilter: IStatusFilterConfig | undefined = standardStatusFilters.find((f: IStatusFilterConfig): boolean =>
          matchesStatusValues(newTicket.status, f.statusValues)
        );
        setActiveFilterId(matchingFilter ? matchingFilter.id : 'mine');
      }
      if (search.trim()) {
        setSearch('');
      }
      showToast(t(TRANSLATION_KEYS.APP_TOAST_TICKET_CREATED, created.id, created.assignedTeam || 'Iticket-ALL'));
    } catch (e) {
      console.error('Error creating new ticket', e);
      const message: string = e instanceof Error ? e.message : 'Unknown SharePoint error';
      showToast(`Failed to create ticket: ${message}`);
      throw e;
    } finally {
      endOperation();
    }
  };

  // Check if configuration is missing
  const isListConfigured: boolean = Boolean(selectedListTitle || selectedListId);

  if (!isListConfigured && !loading && tickets.length === 0) {
    return (
      <ConfigurationPrompt
        onOpenPropertyPane={onOpenPropertyPane}
      />
    );
  }

  return (
    <div className="appGrid" dir={dir} aria-busy={isBusy}>
      <FullScreenLoader
        isOpen={isBusy}
        label={operationLabel || t(TRANSLATION_KEYS.APP_LOADING_TICKETS, 'Loading tickets...')}
      />
      <Sidebar
        openCount={openTicketsCount}
        userName={userDisplayName}
        userRole={currentUserRole}
        userPhotoUrl={currentUserPhoto}
        logoUrl={logoUrl}
        isMobileOpen={isMobileSidebarOpen}
        onCloseMobile={(): void => setIsMobileSidebarOpen(false)}
      />
      <div
        className={`sidebar-veil ${isMobileSidebarOpen ? 'open' : ''}`}
        onClick={(): void => setIsMobileSidebarOpen(false)}
      />

      <div className="main">
        {/* Topbar */}
        <div className="topbar">
          <button
            className="ghost-btn menu-toggle"
            type="button"
            aria-label={t(TRANSLATION_KEYS.APP_TOGGLE_MENU, 'Toggle menu')}
            aria-expanded={isMobileSidebarOpen}
            onClick={(): void => setIsMobileSidebarOpen((prev: boolean): boolean => !prev)}
          >
            <i className="fa-solid fa-bars" />
          </button>
          <div className="search">
            <span className="ic">
              <i className="fa-solid fa-magnifying-glass" />
            </span>
            <input
              ref={searchInputRef}
              id="searchInput"
              placeholder={t(TRANSLATION_KEYS.APP_SEARCH_PLACEHOLDER, 'Search ticket, ID, status or requester...')}
              value={search}
              onChange={(e: React.ChangeEvent<HTMLInputElement>): void => handleSearchChange(e.target.value)}
            />
            <kbd>/</kbd>
          </div>
          <div className="top-actions">
            <button
              className="ghost-btn refresh-btn"
              type="button"
              aria-label={t(TRANSLATION_KEYS.APP_REFRESH_TICKETS, 'Refresh')}
              title={t(TRANSLATION_KEYS.APP_REFRESH_TICKETS, 'Refresh')}
              disabled={isBusy || refreshing}
              onClick={(): void => { void handleRefreshTickets(); }}
            >
              <i className={`fa-solid fa-rotate${refreshing ? ' fa-spin' : ''}`} aria-hidden="true" />
              <span>{t(TRANSLATION_KEYS.APP_REFRESH_TICKETS, 'Refresh')}</span>
            </button>
            <label className="language-picker">
              <i className="fa-solid fa-globe" aria-hidden="true" />
              <select
                className="language-select"
                aria-label="Select language"
                value={language}
                onChange={(event: React.ChangeEvent<HTMLSelectElement>): void => {
                  const nextLanguage: string = event.currentTarget.value;
                  if (isSupportedLanguage(nextLanguage)) {
                    setLanguage(nextLanguage);
                  }
                }}
              >
                <option value="english">English</option>
                <option value="hebrew">עברית</option>
                <option value="spanish">Español</option>
              </select>
              <i className="fa-solid fa-chevron-down language-picker-chevron" aria-hidden="true" />
            </label>
            <button className="btn-primary" id="btnNew" type="button" onClick={(): void => setIsModalOpen(true)}>
              <i className="fa-solid fa-plus" /> {t(TRANSLATION_KEYS.APP_NEW_TICKET_BTN, 'New Ticket')}
            </button>
          </div>
        </div>

        {/* Content */}
        <div className="content">
          <section>
            <div className="page-head" style={{ marginBottom: 18 }}>
              <h1>{t(TRANSLATION_KEYS.APP_WEBPART_TITLE, webPartTitle)}</h1>
              <p>
                {t(TRANSLATION_KEYS.APP_PAGE_SUBTITLE, 'Manage, filter and track service tickets')}
                {selectedListTitle ? ` ${t(TRANSLATION_KEYS.APP_FROM_LIST, 'from list:')} ${selectedListTitle}` : ''}.
              </p>
            </div>

            <div className="panel">
              <div className="panel-head">
                <div className="seg" id="statusSeg">
                  {canViewAllTickets && (
                    <button
                      className={activeFilterId === allTicketsFilter.id ? 'active' : ''}
                      type="button"
                      onClick={(): void => handleFilterChange(allTicketsFilter.id)}
                    >
                      {allTicketsFilter.icon && <i className={`fa-solid ${allTicketsFilter.icon}`} />} {allTicketsFilter.displayName}{' '}
                      <span className="n">{tickets.length}</span>
                    </button>
                  )}
                  {standardStatusFilters.map((sf: IStatusFilterConfig): React.ReactElement => {
                    const normalizedDisplayName: string = (sf.displayName || '').trim().toLowerCase().replace(/[\s\-_]/g, '');
                    const includesReassignStatus: boolean = sf.statusValues.some((value: string): boolean =>
                      value.trim().toLowerCase().replace(/[\s\-_]/g, '') === 'reassign'
                    );
                    const sfDisplayName = normalizedDisplayName === 'reassign' || includesReassignStatus
                      ? t(TRANSLATION_KEYS.STATUS_IN_PROGRESS, 'In Progress')
                      : sf.displayName
                      ? t(sf.displayName) !== sf.displayName
                        ? t(sf.displayName)
                        : sf.id
                        ? t(`status.${sf.id}`) !== `status.${sf.id}`
                          ? t(`status.${sf.id}`)
                          : sf.displayName
                        : sf.displayName
                      : sf.id
                      ? t(`status.${sf.id}`)
                      : '';
                    return (
                      <button
                        key={sf.id}
                        className={activeFilterId === sf.id ? 'active' : ''}
                        type="button"
                        onClick={(): void => handleFilterChange(sf.id)}
                      >
                        {sf.icon && <i className={`fa-solid ${sf.icon}`} />} {sfDisplayName}{' '}
                        <span className="n">{statusCounts[sf.id] || 0}</span>
                      </button>
                    );
                  })}
                  <button
                    className={activeFilterId === 'mine' ? 'active' : ''}
                    type="button"
                    onClick={(): void => handleFilterChange('mine')}
                  >
                    <i className="fa-solid fa-user" /> {t(TRANSLATION_KEYS.APP_MY_TICKETS_TAB, 'My Tickets')} <span className="n">{countMine}</span>
                  </button>
                </div>
              </div>

                <TicketList
                  tickets={paginatedTickets}
                  columns={columnsConfig}
                  statusFilters={statusFilters}
                  sortColumn={sortColumn}
                  sortAscending={sortAscending}
                  enableSorting={enableSorting}
                  onSortChange={handleSortChange}
                  onOpen={handleOpenDrawer}
                />

              {sortedTickets.length > 0 && enablePagination ? (
                <Pagination
                  currentPage={currentPage}
                  totalItems={sortedTickets.length}
                  pageSize={itemsPerPage}
                  onPageChange={(p: number): void => setCurrentPage(p)}
                  onPageSizeChange={(sz: number): void => {
                    setItemsPerPage(sz);
                    setCurrentPage(1);
                  }}
                />
              ) : sortedTickets.length > 0 ? (
                <div className="table-foot">
                  <span id="footCount">
                    {t(TRANSLATION_KEYS.APP_SHOWING_TICKETS_FOOT, sortedTickets.length, tickets.length)}
                  </span>
                </div>
              ) : null}
            </div>
          </section>
        </div>
      </div>

      {/* Ticket Details Drawer */}
      <TicketDetailsDrawer
        ticket={currentTicket}
        isOpen={currentTicketId !== undefined}
        currentUser={userDisplayName}
        currentUserEmail={userEmail}
        canUseManagerActions={canViewAllTickets}
        spContext={spContext}
        statusOptions={statusOptions}
        availableTeams={siteGroups}
        spService={spService}
        selectedList={selectedListTitle || selectedListId}
        commentsListTitle={commentsListTitle}
        commentsFieldMappings={commentsFormFieldInternalNames}
        internalCommentsListTitle={internalCommentsListTitle}
        canViewInternalDiscussion={canViewInternalDiscussion}
        onAddInternalComment={handleAddInternalComment}
        fieldMappings={editFormFieldMappings}
        availableFields={listFields}
        classificationConfig={classificationConfig}
        onClose={handleCloseDrawer}
        onSave={handleSaveDrawer}
        onAddComment={handleAddComment}
        onReassign={handleReassign}
        onReclassify={handleReclassifyTicket}
        onShowToast={showToast}
      />

      {/* New Ticket Modal */}
      <NewTicketModal
        isOpen={isModalOpen}
        nextId={nextId}
        currentUser={userDisplayName}
        classificationConfig={classificationConfig}
        classificationLanguageKeysJson={classificationLanguageKeysJson}
        fieldMappings={newFormFieldMappings}
        availableFields={listFields}
        spService={spService}
        selectedList={selectedListTitle || selectedListId}
        onClose={(): void => setIsModalOpen(false)}
        onSubmit={handleSubmitNewTicket}
      />

      {/* Toast */}
      <Toast message={toastMsg} visible={toastVisible} />
    </div>
  );
};

export default ITicketApp;
