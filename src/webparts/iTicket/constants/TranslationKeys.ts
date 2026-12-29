// Centralized translation key constants for HelpDictionary SharePoint list
// Actual SharePoint Title key mappings are dynamically resolved from SPFx Property Pane "List Translation Keys" JSON.

export const TRANSLATION_KEYS = {
  // Nested Logical Key Structure
  sidebar: {
    logoAlt: "sidebar.logoAlt",
    helpdeskTitle: "sidebar.helpdeskTitle",
    poweredBy: "sidebar.poweredBy",
    generalSection: "sidebar.generalSection",
    ticketsNav: "sidebar.ticketsNav",
    defaultUser: "sidebar.defaultUser",
    defaultRole: "sidebar.defaultRole",
  },
  app: {
    webpartTitle: "app.webpartTitle",
    searchPlaceholder: "app.searchPlaceholder",
    newTicketBtn: "app.newTicketBtn",
    refreshTickets: "app.refreshTickets",
    pageSubtitle: "app.pageSubtitle",
    fromList: "app.fromList",
    myTicketsTab: "app.myTicketsTab",
    loadingTickets: "app.loadingTickets",
    showingTicketsFoot: "app.showingTicketsFoot",
    toastChangesSaved: "app.toastChangesSaved",
    toastSaveError: "app.toastSaveError",
    toastCommentAdded: "app.toastCommentAdded",
    toastCommentError: "app.toastCommentError",
    toastTicketCreated: "app.toastTicketCreated",
    toastTicketsRefreshed: "app.toastTicketsRefreshed",
    toastCreateError: "app.toastCreateError",
    toastAssignedToYou: "app.toastAssignedToYou",
    toastReturnedInProgress: "app.toastReturnedInProgress",
    toastRejectReasonRequired: "app.toastRejectReasonRequired",
  },
  status: {
    all: "status.all",
    open: "status.open",
    new: "status.new",
    inProgress: "status.inProgress",
    waiting: "status.waiting",
    closed: "status.closed",
    rejected: "status.rejected",
  },
  list: {
    sortBy: "list.sortBy",
    noMatchingTickets: "list.noMatchingTickets",
  },
  columns: {
    ticket: "columns.ticket",
    id: "columns.id",
    requester: "columns.requester",
    requesterName: "columns.requesterName",
    status: "columns.status",
    ticketStatus: "columns.ticketStatus",
    classification: "columns.classification",
    category: "columns.category",
    assignee: "columns.assignee",
    assigneeName: "columns.assigneeName",
    treatedBy: "columns.treatedBy",
    dueDate: "columns.dueDate",
    startDate: "columns.startDate",
    created: "columns.created",
    modified: "columns.modified",
    platform: "columns.platform",
    requestType: "columns.requestType",
    team: "columns.team",
    critical: "columns.critical",
    notifyRequester: "columns.notifyRequester",
    description: "columns.description",
    rejectReason: "columns.rejectReason",
  },
  values: {
    request: "values.request",
    issue: "values.issue",
    fault: "values.fault",
    serviceRequest: "values.serviceRequest",
    support: "values.support",
    yes: "values.yes",
    no: "values.no",
  },
  row: {
    criticalTicket: "row.criticalTicket",
    unassigned: "row.unassigned",
    generalCategory: "row.generalCategory",
    week: "row.week",
    yes: "row.yes",
    no: "row.no",
  },
  drawer: {
    ticketDetailsAria: "drawer.ticketDetailsAria",
    requesterLabel: "drawer.requesterLabel",
    createdLabel: "drawer.createdLabel",
    classificationLabel: "drawer.classificationLabel",
    criticalBanner: "drawer.criticalBanner",
    teamLabel: "drawer.teamLabel",
    statusLabel: "drawer.statusLabel",
    assigneeLabel: "drawer.assigneeLabel",
    assigneeLoading: "drawer.assigneeLoading",
    unassignedOption: "drawer.unassignedOption",
    assignToMeBtn: "drawer.assignToMeBtn",
    returnToInProgressBtn: "drawer.returnToInProgressBtn",
    rejectReasonLabel: "drawer.rejectReasonLabel",
    rejectReasonPlaceholder: "drawer.rejectReasonPlaceholder",
    startDateLabel: "drawer.startDateLabel",
    dueDateLabel: "drawer.dueDateLabel",
    optionsLabel: "drawer.optionsLabel",
    criticalOption: "drawer.criticalOption",
    notifyOption: "drawer.notifyOption",
    titleLabel: "drawer.titleLabel",
    titlePlaceholder: "drawer.titlePlaceholder",
    descriptionLabel: "drawer.descriptionLabel",
    descriptionPlaceholder: "drawer.descriptionPlaceholder",
    attachmentsLabel: "drawer.attachmentsLabel",
    noAttachments: "drawer.noAttachments",
    attachFileBtn: "drawer.attachFileBtn",
    timelineLabel: "drawer.timelineLabel",
    loadingTimeline: "drawer.loadingTimeline",
    noHistory: "drawer.noHistory",
    discussionLabel: "drawer.discussionLabel",
    loadingComments: "drawer.loadingComments",
    noComments: "drawer.noComments",
    addCommentPlaceholder: "drawer.addCommentPlaceholder",
    closeBtn: "drawer.closeBtn",
    saveChangesBtn: "drawer.saveChangesBtn",
    submitBtn: "drawer.submitBtn",
    selectOptionPrefix: "drawer.selectOptionPrefix",
    reassignBtn: "drawer.reassignBtn",
    faultDescriptionLabel: "drawer.faultDescriptionLabel",
    faultDescReadonly: "drawer.faultDescReadonly",
    faultDescEditable: "drawer.faultDescEditable",
    readonlyBadge: "drawer.readonlyBadge",
    editableBadge: "drawer.editableBadge",
    noFaultDesc: "drawer.noFaultDesc",
    faultDescFootReadonly: "drawer.faultDescFootReadonly",
    faultDescFootEditable: "drawer.faultDescFootEditable",
    charCount: "drawer.charCount",
  },
  modal: {
    newServiceTicket: "modal.newServiceTicket",
    requestHeader: "modal.requestHeader",
    classificationHeader: "modal.classificationHeader",
    requestTypeLabel: "modal.requestTypeLabel",
    categoryLabel: "modal.categoryLabel",
    platformLabel: "modal.platformLabel",
    selectPlaceholder: "modal.selectPlaceholder",
    teamRoutingHint: "modal.teamRoutingHint",
    titleLabel: "modal.titleLabel",
    titlePlaceholder: "modal.titlePlaceholder",
    descriptionLabel: "modal.descriptionLabel",
    descriptionPlaceholder: "modal.descriptionPlaceholder",
    startDateLabel: "modal.startDateLabel",
    dueDateLabel: "modal.dueDateLabel",
    attachmentsLabel: "modal.attachmentsLabel",
    dragFilesHere: "modal.dragFilesHere",
    browse: "modal.browse",
    notifyLabel: "modal.notifyLabel",
    criticalLabel: "modal.criticalLabel",
    cancelBtn: "modal.cancelBtn",
    submittingBtn: "modal.submittingBtn",
    submitBtn: "modal.submitBtn",
  },
  config: {
    title: "config.title",
    subtitle: "config.subtitle",
    step1Title: "config.step1Title",
    step1Desc: "config.step1Desc",
    step2Title: "config.step2Title",
    step2Desc: "config.step2Desc",
    step3Title: "config.step3Title",
    step3Desc: "config.step3Desc",
    configureBtn: "config.configureBtn",
  },
  pagination: {
    showing: "pagination.showing",
    to: "pagination.to",
    of: "pagination.of",
    tickets: "pagination.tickets",
    perPage: "pagination.perPage",
    firstPage: "pagination.firstPage",
    previousPage: "pagination.previousPage",
    nextPage: "pagination.nextPage",
    lastPage: "pagination.lastPage",
  },

  // Flat Screaming Snake Case properties for backwards compatibility
  SIDEBAR_LOGO_ALT: "sidebar.logoAlt",
  SIDEBAR_HELPDESK_TITLE: "sidebar.helpdeskTitle",
  SIDEBAR_POWERED_BY: "sidebar.poweredBy",
  SIDEBAR_GENERAL_SECTION: "sidebar.generalSection",
  SIDEBAR_TICKETS_NAV: "sidebar.ticketsNav",
  SIDEBAR_DEFAULT_USER: "sidebar.defaultUser",
  SIDEBAR_DEFAULT_ROLE: "sidebar.defaultRole",

  APP_WEBPART_TITLE: "app.webpartTitle",
  APP_TOGGLE_MENU: "app.toggleMenu",
  APP_SEARCH_PLACEHOLDER: "app.searchPlaceholder",
  APP_NEW_TICKET_BTN: "app.newTicketBtn",
  APP_REFRESH_TICKETS: "app.refreshTickets",
  APP_PAGE_SUBTITLE: "app.pageSubtitle",
  APP_FROM_LIST: "app.fromList",
  APP_MY_TICKETS_TAB: "app.myTicketsTab",
  APP_LOADING_TICKETS: "app.loadingTickets",
  APP_SHOWING_TICKETS_FOOT: "app.showingTicketsFoot",
  APP_TOAST_CHANGES_SAVED: "app.toastChangesSaved",
  APP_TOAST_SAVE_ERROR: "app.toastSaveError",
  APP_TOAST_COMMENT_ADDED: "app.toastCommentAdded",
  APP_TOAST_COMMENT_ERROR: "app.toastCommentError",
  APP_TOAST_TICKET_CREATED: "app.toastTicketCreated",
  APP_TOAST_TICKETS_REFRESHED: "app.toastTicketsRefreshed",
  APP_TOAST_CREATE_ERROR: "app.toastCreateError",
  APP_TOAST_ASSIGNED_TO_YOU: "app.toastAssignedToYou",
  APP_TOAST_RETURNED_IN_PROGRESS: "app.toastReturnedInProgress",
  APP_TOAST_REJECT_REASON_REQUIRED: "app.toastRejectReasonRequired",

  STATUS_ALL: "status.all",
  STATUS_OPEN: "status.open",
  STATUS_NEW: "status.new",
  STATUS_IN_PROGRESS: "status.inProgress",
  STATUS_WAITING: "status.waiting",
  STATUS_CLOSED: "status.closedOnly",
  STATUS_REJECTED: "status.rejected",

  LIST_SORT_BY: "list.sortBy",
  LIST_NO_MATCHING_TICKETS: "list.noMatchingTickets",

  ROW_CRITICAL_TICKET: "row.criticalTicket",
  ROW_UNASSIGNED: "row.unassigned",
  ROW_GENERAL_CATEGORY: "row.generalCategory",
  ROW_WEEK: "row.week",
  ROW_YES: "row.yes",
  ROW_NO: "row.no",

  DRAWER_TICKET_DETAILS_ARIA: "drawer.ticketDetailsAria",
  DRAWER_REQUESTER_LABEL: "drawer.requesterLabel",
  DRAWER_CREATED_LABEL: "drawer.createdLabel",
  DRAWER_CLASSIFICATION_LABEL: "drawer.classificationLabel",
  DRAWER_CRITICAL_BANNER: "drawer.criticalBanner",
  DRAWER_TEAM_LABEL: "drawer.teamLabel",
  DRAWER_STATUS_LABEL: "drawer.statusLabel",
  DRAWER_ASSIGNEE_LABEL: "drawer.assigneeLabel",
  DRAWER_ASSIGNEE_LOADING: "drawer.assigneeLoading",
  DRAWER_UNASSIGNED_OPTION: "drawer.unassignedOption",
  DRAWER_ASSIGN_TO_ME_BTN: "drawer.assignToMeBtn",
  DRAWER_RETURN_TO_IN_PROGRESS_BTN: "drawer.returnToInProgressBtn",
  DRAWER_REJECT_REASON_LABEL: "drawer.rejectReasonLabel",
  DRAWER_REJECT_REASON_PLACEHOLDER: "drawer.rejectReasonPlaceholder",
  DRAWER_START_DATE_LABEL: "drawer.startDateLabel",
  DRAWER_DUE_DATE_LABEL: "drawer.dueDateLabel",
  DRAWER_OPTIONS_LABEL: "drawer.optionsLabel",
  DRAWER_CRITICAL_OPTION: "drawer.criticalOption",
  DRAWER_NOTIFY_OPTION: "drawer.notifyOption",
  DRAWER_TITLE_LABEL: "drawer.titleLabel",
  DRAWER_TITLE_PLACEHOLDER: "drawer.titlePlaceholder",
  DRAWER_DESCRIPTION_LABEL: "drawer.descriptionLabel",
  DRAWER_DESCRIPTION_PLACEHOLDER: "drawer.descriptionPlaceholder",
  DRAWER_ATTACHMENTS_LABEL: "drawer.attachmentsLabel",
  DRAWER_NO_ATTACHMENTS: "drawer.noAttachments",
  DRAWER_ATTACH_FILE_BTN: "drawer.attachFileBtn",
  DRAWER_TIMELINE_LABEL: "drawer.timelineLabel",
  DRAWER_LOADING_TIMELINE: "drawer.loadingTimeline",
  DRAWER_NO_HISTORY: "drawer.noHistory",
  DRAWER_DISCUSSION_LABEL: "drawer.discussionLabel",
  DRAWER_LOADING_COMMENTS: "drawer.loadingComments",
  DRAWER_NO_COMMENTS: "drawer.noComments",
  DRAWER_ADD_COMMENT_PLACEHOLDER: "drawer.addCommentPlaceholder",
  DRAWER_CLOSE_BTN: "drawer.closeBtn",
  DRAWER_SAVE_CHANGES_BTN: "drawer.saveChangesBtn",
  DRAWER_SUBMIT_BTN: "drawer.submitBtn",
  DRAWER_SELECT_OPTION_PREFIX: "drawer.selectOptionPrefix",
  DRAWER_REASSIGN_BTN: "drawer.reassignBtn",
  DRAWER_FAULT_DESCRIPTION_LABEL: "drawer.faultDescriptionLabel",
  DRAWER_FAULT_DESC_READONLY: "drawer.faultDescReadonly",
  DRAWER_FAULT_DESC_EDITABLE: "drawer.faultDescEditable",
  DRAWER_READONLY_BADGE: "drawer.readonlyBadge",
  DRAWER_EDITABLE_BADGE: "drawer.editableBadge",
  DRAWER_NO_FAULT_DESC: "drawer.noFaultDesc",
  DRAWER_FAULT_DESC_FOOT_READONLY: "drawer.faultDescFootReadonly",
  DRAWER_FAULT_DESC_FOOT_EDITABLE: "drawer.faultDescFootEditable",
  DRAWER_CHAR_COUNT: "drawer.charCount",

  MODAL_NEW_SERVICE_TICKET: "modal.newServiceTicket",
  MODAL_REQUEST_HEADER: "modal.requestHeader",
  MODAL_CLASSIFICATION_HEADER: "modal.classificationHeader",
  MODAL_REQUEST_TYPE_LABEL: "modal.requestTypeLabel",
  MODAL_CATEGORY_LABEL: "modal.categoryLabel",
  MODAL_PLATFORM_LABEL: "modal.platformLabel",
  MODAL_SELECT_PLACEHOLDER: "modal.selectPlaceholder",
  MODAL_TEAM_ROUTING_HINT: "modal.teamRoutingHint",
  MODAL_TITLE_LABEL: "modal.titleLabel",
  MODAL_TITLE_PLACEHOLDER: "modal.titlePlaceholder",
  MODAL_DESCRIPTION_LABEL: "modal.descriptionLabel",
  MODAL_DESCRIPTION_PLACEHOLDER: "modal.descriptionPlaceholder",
  MODAL_START_DATE_LABEL: "modal.startDateLabel",
  MODAL_DUE_DATE_LABEL: "modal.dueDateLabel",
  MODAL_ATTACHMENTS_LABEL: "modal.attachmentsLabel",
  MODAL_DRAG_FILES_HERE: "modal.dragFilesHere",
  MODAL_BROWSE: "modal.browse",
  MODAL_NOTIFY_LABEL: "modal.notifyLabel",
  MODAL_CRITICAL_LABEL: "modal.criticalLabel",
  MODAL_CANCEL_BTN: "modal.cancelBtn",
  MODAL_SUBMITTING_BTN: "modal.submittingBtn",
  MODAL_SUBMIT_BTN: "modal.submitBtn",

  CONFIG_TITLE: "config.title",
  CONFIG_SUBTITLE: "config.subtitle",
  CONFIG_STEP1_TITLE: "config.step1Title",
  CONFIG_STEP1_DESC: "config.step1Desc",
  CONFIG_STEP2_TITLE: "config.step2Title",
  CONFIG_STEP2_DESC: "config.step2Desc",
  CONFIG_STEP3_TITLE: "config.step3Title",
  CONFIG_STEP3_DESC: "config.step3Desc",
  CONFIG_CONFIGURE_BTN: "config.configureBtn",

  PAGINATION_SHOWING: "pagination.showing",
  PAGINATION_TO: "pagination.to",
  PAGINATION_OF: "pagination.of",
  PAGINATION_TICKETS: "pagination.tickets",
  PAGINATION_PER_PAGE: "pagination.perPage",
  PAGINATION_FIRST_PAGE: "pagination.firstPage",
  PAGINATION_PREVIOUS_PAGE: "pagination.previousPage",
  PAGINATION_NEXT_PAGE: "pagination.nextPage",
  PAGINATION_LAST_PAGE: "pagination.lastPage",
};

export interface ITranslationItem {
  helpITicketEnglish?: string;
  helpITicketHebrew?: string;
  helpITicketSpanish?: string;
}

/** Maps application keys to HelpDictionary item titles; administrators can override this mapping. */
export const DEFAULT_LIST_TRANSLATION_KEYS = {
  sidebar: {
    logoAlt: "Sidebar_LogoAlt",
    helpdeskTitle: "Sidebar_HelpdeskTitle",
    poweredBy: "Sidebar_PoweredBy",
    generalSection: "Sidebar_GeneralSection",
    ticketsNav: "Sidebar_TicketsNav",
    defaultUser: "Sidebar_DefaultUser",
    defaultRole: "Sidebar_DefaultRole",
  },
  app: {
    webpartTitle: "App_WebPartTitle",
    searchPlaceholder: "App_SearchPlaceholder",
    newTicketBtn: "App_NewTicketBtn",
    refreshTickets: "App_RefreshTickets",
    pageSubtitle: "App_PageSubtitle",
    fromList: "App_FromList",
    myTicketsTab: "App_MyTicketsTab",
    loadingTickets: "App_LoadingTickets",
    showingTicketsFoot: "App_ShowingTicketsFoot",
    toastChangesSaved: "App_ToastChangesSaved",
    toastSaveError: "App_ToastSaveError",
    toastCommentAdded: "App_ToastCommentAdded",
    toastCommentError: "App_ToastCommentError",
    toastTicketCreated: "App_ToastTicketCreated",
    toastTicketsRefreshed: "App_ToastTicketsRefreshed",
    toastCreateError: "App_ToastCreateError",
    toastAssignedToYou: "App_ToastAssignedToYou",
    toastReturnedInProgress: "App_ToastReturnedInProgress",
    toastRejectReasonRequired: "App_ToastRejectReasonRequired",
  },
  status: {
    all: "Status_All",
    open: "Status_Open",
    new: "Status_New",
    inProgress: "Status_InProgress",
    waiting: "Status_Waiting",
    closed: "Status_Closed",
    rejected: "Status_Rejected",
  },
  list: {
    sortBy: "List_SortBy",
    noMatchingTickets: "List_NoMatchingTickets",
  },
  columns: {
    ticket: "Columns_Ticket",
    id: "Columns_ID",
    requester: "Columns_Requester",
    requesterName: "Columns_Requester",
    status: "Columns_Status",
    ticketStatus: "Columns_Status",
    classification: "Columns_Classification",
    category: "Columns_Category",
    assignee: "Columns_Assignee",
    assigneeName: "Columns_Assignee",
    treatedBy: "Columns_Assignee",
    dueDate: "Columns_DueDate",
    startDate: "Columns_StartDate",
    created: "Columns_Created",
    modified: "Columns_Modified",
    platform: "Columns_Platform",
    requestType: "Columns_RequestType",
    team: "Columns_Team",
    critical: "Columns_Critical",
    notifyRequester: "Columns_NotifyRequester",
    description: "Columns_Description",
    rejectReason: "Columns_RejectReason",
  },
  values: {
    request: "Values_Request",
    issue: "Values_Issue",
    fault: "Values_Fault",
    serviceRequest: "Values_ServiceRequest",
    support: "Values_Support",
    yes: "Values_Yes",
    no: "Values_No",
  },
  row: {
    criticalTicket: "Row_CriticalTicket",
    unassigned: "Row_Unassigned",
    generalCategory: "Row_GeneralCategory",
    week: "Row_Week",
    yes: "Row_Yes",
    no: "Row_No",
  },
  drawer: {
    ticketDetailsAria: "Drawer_TicketDetailsAria",
    requesterLabel: "Drawer_RequesterLabel",
    createdLabel: "Drawer_CreatedLabel",
    classificationLabel: "Drawer_ClassificationLabel",
    criticalBanner: "Drawer_CriticalBanner",
    teamLabel: "Drawer_TeamLabel",
    statusLabel: "Drawer_StatusLabel",
    assigneeLabel: "Drawer_AssigneeLabel",
    assigneeLoading: "Drawer_AssigneeLoading",
    unassignedOption: "Drawer_UnassignedOption",
    assignToMeBtn: "Drawer_AssignToMeBtn",
    returnToInProgressBtn: "Drawer_ReturnToInProgressBtn",
    rejectReasonLabel: "Drawer_RejectReasonLabel",
    rejectReasonPlaceholder: "Drawer_RejectReasonPlaceholder",
    startDateLabel: "Drawer_StartDateLabel",
    dueDateLabel: "Drawer_DueDateLabel",
    optionsLabel: "Drawer_OptionsLabel",
    criticalOption: "Drawer_CriticalOption",
    notifyOption: "Drawer_NotifyOption",
    titleLabel: "Drawer_TitleLabel",
    titlePlaceholder: "Drawer_TitlePlaceholder",
    descriptionLabel: "Drawer_DescriptionLabel",
    descriptionPlaceholder: "Drawer_DescriptionPlaceholder",
    attachmentsLabel: "Drawer_AttachmentsLabel",
    noAttachments: "Drawer_NoAttachments",
    attachFileBtn: "Drawer_AttachFileBtn",
    timelineLabel: "Drawer_TimelineLabel",
    loadingTimeline: "Drawer_LoadingTimeline",
    noHistory: "Drawer_NoHistory",
    discussionLabel: "Drawer_DiscussionLabel",
    loadingComments: "Drawer_LoadingComments",
    noComments: "Drawer_NoComments",
    addCommentPlaceholder: "Drawer_AddCommentPlaceholder",
    closeBtn: "Drawer_CloseBtn",
    saveChangesBtn: "Drawer_SaveChangesBtn",
    submitBtn: "Drawer_SubmitBtn",
    selectOptionPrefix: "Drawer_SelectOptionPrefix",
    reassignBtn: "Drawer_ReassignBtn",
    faultDescriptionLabel: "Drawer_FaultDescriptionLabel",
    faultDescReadonly: "Drawer_FaultDescReadonly",
    faultDescEditable: "Drawer_FaultDescEditable",
    readonlyBadge: "Drawer_ReadonlyBadge",
    editableBadge: "Drawer_EditableBadge",
    noFaultDesc: "Drawer_NoFaultDesc",
    faultDescFootReadonly: "Drawer_FaultDescFootReadonly",
    faultDescFootEditable: "Drawer_FaultDescFootEditable",
    charCount: "Drawer_CharCount",
  },
  modal: {
    newServiceTicket: "Modal_NewServiceTicket",
    requestHeader: "Modal_RequestHeader",
    classificationHeader: "Modal_ClassificationHeader",
    requestTypeLabel: "Modal_RequestTypeLabel",
    categoryLabel: "Modal_CategoryLabel",
    platformLabel: "Modal_PlatformLabel",
    selectPlaceholder: "Modal_SelectPlaceholder",
    teamRoutingHint: "Modal_TeamRoutingHint",
    titleLabel: "Modal_TitleLabel",
    titlePlaceholder: "Modal_TitlePlaceholder",
    descriptionLabel: "Modal_DescriptionLabel",
    descriptionPlaceholder: "Modal_DescriptionPlaceholder",
    startDateLabel: "Modal_StartDateLabel",
    dueDateLabel: "Modal_DueDateLabel",
    attachmentsLabel: "Modal_AttachmentsLabel",
    dragFilesHere: "Modal_DragFilesHere",
    browse: "Modal_Browse",
    notifyLabel: "Modal_NotifyLabel",
    criticalLabel: "Modal_CriticalLabel",
    cancelBtn: "Modal_CancelBtn",
    submittingBtn: "Modal_SubmittingBtn",
    submitBtn: "Modal_SubmitBtn",
  },
  config: {
    title: "Config_Title",
    subtitle: "Config_Subtitle",
    step1Title: "Config_Step1Title",
    step1Desc: "Config_Step1Desc",
    step2Title: "Config_Step2Title",
    step2Desc: "Config_Step2Desc",
    step3Title: "Config_Step3Title",
    step3Desc: "Config_Step3Desc",
    configureBtn: "Config_ConfigureBtn",
  },
  pagination: {
    showing: "Pagination_Showing",
    to: "Pagination_To",
    of: "Pagination_Of",
    tickets: "Pagination_Tickets",
    perPage: "Pagination_PerPage",
    firstPage: "Pagination_FirstPage",
    previousPage: "Pagination_PreviousPage",
    nextPage: "Pagination_NextPage",
    lastPage: "Pagination_LastPage",
  },
};

/** Built-in English, Hebrew, and Spanish fallback text when a dictionary item is unavailable. */
export const DEFAULT_TRANSLATIONS: Record<string, ITranslationItem> = {
  // Keyed by logical key and default SharePoint title
  "sidebar.logoAlt": {
    helpITicketEnglish: "Logo",
    helpITicketHebrew: "לוגו",
    helpITicketSpanish: "Logotipo",
  },
  Sidebar_LogoAlt: {
    helpITicketEnglish: "Logo",
    helpITicketHebrew: "לוגו",
    helpITicketSpanish: "Logotipo",
  },

  "sidebar.helpdeskTitle": {
    helpITicketEnglish: "Dan-IT-Portal",
    helpITicketHebrew: "דן-IT-פורטל",
    helpITicketSpanish: "Portal Dan-IT",
  },
  Sidebar_HelpdeskTitle: {
    helpITicketEnglish: "Dan-IT-Portal",
    helpITicketHebrew: "דן-IT-פורטל",
    helpITicketSpanish: "Portal Dan-IT",
  },
  helpdeskTitle: {
    helpITicketEnglish: "Dan-IT-Portal",
    helpITicketHebrew: "דן-IT-פורטל",
    helpITicketSpanish: "Portal Dan-IT",
  },

  "sidebar.poweredBy": {
    helpITicketEnglish: "Powered by SharePoint Online",
    helpITicketHebrew: "מופעל על ידי SharePoint Online",
    helpITicketSpanish: "Desarrollado por SharePoint Online",
  },
  Sidebar_PoweredBy: {
    helpITicketEnglish: "Powered by SharePoint Online",
    helpITicketHebrew: "מופעל על ידי SharePoint Online",
    helpITicketSpanish: "Desarrollado por SharePoint Online",
  },
  poweredBy: {
    helpITicketEnglish: "Powered by SharePoint Online",
    helpITicketHebrew: "מופעל על ידי SharePoint Online",
    helpITicketSpanish: "Desarrollado por SharePoint Online",
  },

  "sidebar.generalSection": {
    helpITicketEnglish: "General",
    helpITicketHebrew: "כללי",
    helpITicketSpanish: "General",
  },
  Sidebar_GeneralSection: {
    helpITicketEnglish: "General",
    helpITicketHebrew: "כללי",
    helpITicketSpanish: "General",
  },
  generalSection: {
    helpITicketEnglish: "General",
    helpITicketHebrew: "כללי",
    helpITicketSpanish: "General",
  },

  "sidebar.ticketsNav": {
    helpITicketEnglish: "Tickets",
    helpITicketHebrew: "פניות",
    helpITicketSpanish: "Tickets",
  },
  Sidebar_TicketsNav: {
    helpITicketEnglish: "Tickets",
    helpITicketHebrew: "כרטיסים",
    helpITicketSpanish: "Tickets",
  },
  ticketsNav: {
    helpITicketEnglish: "Tickets",
    helpITicketHebrew: "פניות",
    helpITicketSpanish: "Tickets",
  },

  "sidebar.defaultUser": {
    helpITicketEnglish: "User",
    helpITicketHebrew: "משתמש",
    helpITicketSpanish: "Usuario",
  },
  Sidebar_DefaultUser: {
    helpITicketEnglish: "User",
    helpITicketHebrew: "משתמש",
    helpITicketSpanish: "Usuario",
  },

  "sidebar.defaultRole": {
    helpITicketEnglish: "System Admin",
    helpITicketHebrew: "מנהל מערכת",
    helpITicketSpanish: "Administrador del sistema",
  },
  Sidebar_DefaultRole: {
    helpITicketEnglish: "System Admin",
    helpITicketHebrew: "מנהל מערכת",
    helpITicketSpanish: "Administrador del sistema",
  },

  "app.webpartTitle": {
    helpITicketEnglish: "Service Tickets",
    helpITicketHebrew: "פניות שירות",
    helpITicketSpanish: "Tickets de Servicio",
  },
  App_WebPartTitle: {
    helpITicketEnglish: "Service Tickets",
    helpITicketHebrew: "פניות שירות",
    helpITicketSpanish: "Tickets de Servicio",
  },
  webpartTitle: {
    helpITicketEnglish: "Service Tickets",
    helpITicketHebrew: "פניות שירות",
    helpITicketSpanish: "Tickets de Servicio",
  },

  "app.searchPlaceholder": {
    helpITicketEnglish: "Search ticket, ID, status, requester or week...",
    helpITicketHebrew: "חיפוש פנייה, מזהה, סטטוס, מבקש או שבוע...",
    helpITicketSpanish: "Buscar ticket, ID, estado, solicitante o semana...",
  },
  App_SearchPlaceholder: {
    helpITicketEnglish: "Search ticket, ID, status, requester or week...",
    helpITicketHebrew: "חיפוש פנייה, מזהה, סטטוס, מבקש או שבוע...",
    helpITicketSpanish: "Buscar ticket, ID, estado, solicitante o semana...",
  },
  searchPlaceholder: {
    helpITicketEnglish: "Search ticket, ID, status, requester or week...",
    helpITicketHebrew: "חיפוש פנייה, מזהה, סטטוס, מבקש או שבוע...",
    helpITicketSpanish: "Buscar ticket, ID, estado, solicitante o semana...",
  },

  "app.newTicketBtn": {
    helpITicketEnglish: "New Ticket",
    helpITicketHebrew: "פנייה חדשה",
    helpITicketSpanish: "Nuevo Ticket",
  },
  "app.toggleMenu": {
    helpITicketEnglish: "Toggle menu",
    helpITicketHebrew: "פתיחת/סגירת תפריט",
    helpITicketSpanish: "Alternar menú",
  },
  App_NewTicketBtn: {
    helpITicketEnglish: "New Ticket",
    helpITicketHebrew: "פנייה חדשה",
    helpITicketSpanish: "Nuevo Ticket",
  },
  newTicketBtn: {
    helpITicketEnglish: "New Ticket",
    helpITicketHebrew: "פנייה חדשה",
    helpITicketSpanish: "Nuevo Ticket",
  },

  "app.refreshTickets": {
    helpITicketEnglish: "Refresh",
    helpITicketHebrew: "רענן",
    helpITicketSpanish: "Actualizar",
  },
  App_RefreshTickets: {
    helpITicketEnglish: "Refresh",
    helpITicketHebrew: "רענן",
    helpITicketSpanish: "Actualizar",
  },
  refreshTickets: {
    helpITicketEnglish: "Refresh",
    helpITicketHebrew: "רענן",
    helpITicketSpanish: "Actualizar",
  },

  "app.pageSubtitle": {
    helpITicketEnglish: "Manage, filter and track service tickets",
    helpITicketHebrew: "ניהול, סינון ומעקב אחר פניות שירות",
    helpITicketSpanish: "Gestionar, filtrar y realizar seguimiento de tickets",
  },
  App_PageSubtitle: {
    helpITicketEnglish: "Manage, filter and track service tickets",
    helpITicketHebrew: "ניהול, סינון ומעקב אחר פניות שירות",
    helpITicketSpanish: "Gestionar, filtrar y realizar seguimiento de tickets",
  },
  pageSubtitle: {
    helpITicketEnglish: "Manage, filter and track service tickets",
    helpITicketHebrew: "ניהול, סינון ומעקב אחר פניות שירות",
    helpITicketSpanish: "Gestionar, filtrar y realizar seguimiento de tickets",
  },

  "app.fromList": {
    helpITicketEnglish: "from list:",
    helpITicketHebrew: "מהרשימה:",
    helpITicketSpanish: "de la lista:",
  },
  App_FromList: {
    helpITicketEnglish: "from list:",
    helpITicketHebrew: "מהרשימה:",
    helpITicketSpanish: "de la lista:",
  },
  fromList: {
    helpITicketEnglish: "from list:",
    helpITicketHebrew: "מהרשימה:",
    helpITicketSpanish: "de la lista:",
  },

  "app.myTicketsTab": {
    helpITicketEnglish: "My Tickets",
    helpITicketHebrew: "הפניות שלי",
    helpITicketSpanish: "Mis Tickets",
  },
  App_MyTicketsTab: {
    helpITicketEnglish: "My Tickets",
    helpITicketHebrew: "הפניות שלי",
    helpITicketSpanish: "Mis Tickets",
  },
  myTicketsTab: {
    helpITicketEnglish: "My Tickets",
    helpITicketHebrew: "הפניות שלי",
    helpITicketSpanish: "Mis Tickets",
  },

  "app.loadingTickets": {
    helpITicketEnglish: "Loading tickets…",
    helpITicketHebrew: "טוען פניות…",
    helpITicketSpanish: "Cargando tickets…",
  },
  App_LoadingTickets: {
    helpITicketEnglish: "Loading tickets…",
    helpITicketHebrew: "טוען פניות…",
    helpITicketSpanish: "Cargando tickets…",
  },
  loadingTickets: {
    helpITicketEnglish: "Loading tickets…",
    helpITicketHebrew: "טוען פניות…",
    helpITicketSpanish: "Cargando tickets…",
  },

  "app.showingTicketsFoot": {
    helpITicketEnglish: "Showing {0} of {1} tickets",
    helpITicketHebrew: "מציג {0} מתוך {1} פניות",
    helpITicketSpanish: "Mostrando {0} de {1} tickets",
  },
  App_ShowingTicketsFoot: {
    helpITicketEnglish: "Showing {0} of {1} tickets",
    helpITicketHebrew: "מציג {0} מתוך {1} פניות",
    helpITicketSpanish: "Mostrando {0} de {1} tickets",
  },
  showingTicketsFoot: {
    helpITicketEnglish: "Showing {0} of {1} tickets",
    helpITicketHebrew: "מציג {0} מתוך {1} פניות",
    helpITicketSpanish: "Mostrando {0} de {1} tickets",
  },

  "app.toastChangesSaved": {
    helpITicketEnglish: "Changes saved successfully",
    helpITicketHebrew: "השינויים נשמרו בהצלחה",
    helpITicketSpanish: "Cambios guardados con éxito",
  },
  App_ToastChangesSaved: {
    helpITicketEnglish: "Changes saved successfully",
    helpITicketHebrew: "השינויים נשמרו בהצלחה",
    helpITicketSpanish: "Cambios guardados con éxito",
  },

  "app.toastSaveError": {
    helpITicketEnglish:
      "Failed to save ticket changes. Please check list permissions.",
    helpITicketHebrew: "נכשל בשמירת שינויי הפנייה. אנא בדוק הרשאות רשימה.",
    helpITicketSpanish:
      "Error al guardar cambios. Compruebe los permisos de la lista.",
  },
  App_ToastSaveError: {
    helpITicketEnglish:
      "Failed to save ticket changes. Please check list permissions.",
    helpITicketHebrew: "נכשל בשמירת שינויי הפנייה. אנא בדוק הרשאות רשימה.",
    helpITicketSpanish:
      "Error al guardar cambios. Compruebe los permisos de la lista.",
  },

  "app.toastCommentAdded": {
    helpITicketEnglish: "Comment added",
    helpITicketHebrew: "הערה נוספה",
    helpITicketSpanish: "Comentario añadido",
  },
  App_ToastCommentAdded: {
    helpITicketEnglish: "Comment added",
    helpITicketHebrew: "הערה נוספה",
    helpITicketSpanish: "Comentario añadido",
  },

  "app.toastCommentError": {
    helpITicketEnglish: "Failed to add comment",
    helpITicketHebrew: "נכשל בהוספת הערה",
    helpITicketSpanish: "Error al añadir comentario",
  },
  App_ToastCommentError: {
    helpITicketEnglish: "Failed to add comment",
    helpITicketHebrew: "נכשל בהוספת הערה",
    helpITicketSpanish: "Error al añadir comentario",
  },

  "app.toastTicketCreated": {
    helpITicketEnglish: "Ticket #{0} created and routed to {1}",
    helpITicketHebrew: "פנייה #{0} נוצרה ונותבה ל-{1}",
    helpITicketSpanish: "Ticket #{0} creado y enrutado a {1}",
  },
  App_ToastTicketCreated: {
    helpITicketEnglish: "Ticket #{0} created and routed to {1}",
    helpITicketHebrew: "פנייה #{0} נוצרה ונותבה ל-{1}",
    helpITicketSpanish: "Ticket #{0} creado y enrutado a {1}",
  },
  "app.toastTicketsRefreshed": {
    helpITicketEnglish: "Tickets refreshed successfully.",
    helpITicketHebrew: "הפניות רועננו בהצלחה.",
    helpITicketSpanish: "Los tickets se actualizaron correctamente.",
  },
  App_ToastTicketsRefreshed: {
    helpITicketEnglish: "Tickets refreshed successfully.",
    helpITicketHebrew: "הפניות רועננו בהצלחה.",
    helpITicketSpanish: "Los tickets se actualizaron correctamente.",
  },
  toastTicketsRefreshed: {
    helpITicketEnglish: "Tickets refreshed successfully.",
    helpITicketHebrew: "הפניות רועננו בהצלחה.",
    helpITicketSpanish: "Los tickets se actualizaron correctamente.",
  },

  "app.toastCreateError": {
    helpITicketEnglish:
      "Failed to create ticket. Please check list permissions.",
    helpITicketHebrew: "נכשל ביצירת פנייה. אנא בדוק הרשאות רשימה.",
    helpITicketSpanish:
      "Error al crear el ticket. Compruebe los permisos de la lista.",
  },
  App_ToastCreateError: {
    helpITicketEnglish:
      "Failed to create ticket. Please check list permissions.",
    helpITicketHebrew: "נכשל ביצירת פנייה. אנא בדוק הרשאות רשימה.",
    helpITicketSpanish:
      "Error al crear el ticket. Compruebe los permisos de la lista.",
  },

  "app.toastAssignedToYou": {
    helpITicketEnglish: "Ticket assigned to you",
    helpITicketHebrew: "הפנייה שוייכה אליך",
    helpITicketSpanish: "Ticket asignado a usted",
  },
  App_ToastAssignedToYou: {
    helpITicketEnglish: "Ticket assigned to you",
    helpITicketHebrew: "הפנייה שוייכה אליך",
    helpITicketSpanish: "Ticket asignado a usted",
  },

  "app.toastReturnedInProgress": {
    helpITicketEnglish: "Status returned to In Progress",
    helpITicketHebrew: "הסטטוס הוחזר בטיפול",
    helpITicketSpanish: "El estado volvió a En progreso",
  },
  App_ToastReturnedInProgress: {
    helpITicketEnglish: "Status returned to In Progress",
    helpITicketHebrew: "הסטטוס הוחזר בטיפול",
    helpITicketSpanish: "El estado volvió a En progreso",
  },

  "app.toastRejectReasonRequired": {
    helpITicketEnglish: "A Reject closure requires a reason",
    helpITicketHebrew: "סגירה כנדחה דורשת נימוק",
    helpITicketSpanish: "El rechazo requiere un motivo",
  },
  App_ToastRejectReasonRequired: {
    helpITicketEnglish: "A Reject closure requires a reason",
    helpITicketHebrew: "סגירה כנדחה דורשת נימוק",
    helpITicketSpanish: "El rechazo requiere un motivo",
  },

  "status.all": {
    helpITicketEnglish: "All",
    helpITicketHebrew: "הכל",
    helpITicketSpanish: "Todos",
  },
  Status_All: {
    helpITicketEnglish: "All",
    helpITicketHebrew: "הכל",
    helpITicketSpanish: "Todos",
  },

  "status.open": {
    helpITicketEnglish: "Open",
    helpITicketHebrew: "פתוח",
    helpITicketSpanish: "Abierto",
  },
  Status_Open: {
    helpITicketEnglish: "Open",
    helpITicketHebrew: "פתוח",
    helpITicketSpanish: "Abierto",
  },

  "status.new": {
    helpITicketEnglish: "New",
    helpITicketHebrew: "חדש",
    helpITicketSpanish: "Nuevo",
  },
  Status_New: {
    helpITicketEnglish: "New",
    helpITicketHebrew: "חדש",
    helpITicketSpanish: "Nuevo",
  },

  "status.inProgress": {
    helpITicketEnglish: "In Progress",
    helpITicketHebrew: "בטיפול",
    helpITicketSpanish: "En progreso",
  },
  Status_InProgress: {
    helpITicketEnglish: "In Progress",
    helpITicketHebrew: "בטיפול",
    helpITicketSpanish: "En progreso",
  },

  "status.waiting": {
    helpITicketEnglish: "Waiting",
    helpITicketHebrew: "ממתין",
    helpITicketSpanish: "En espera",
  },
  Status_Waiting: {
    helpITicketEnglish: "Waiting",
    helpITicketHebrew: "ממתין",
    helpITicketSpanish: "En espera",
  },

  "status.closed": {
    helpITicketEnglish: "Closed",
    helpITicketHebrew: "סגור",
    helpITicketSpanish: "Cerrado",
  },
  "status.closedOnly": {
    helpITicketEnglish: "Closed",
    helpITicketHebrew: "סגור",
    helpITicketSpanish: "Cerrado",
  },
  Status_Closed: {
    helpITicketEnglish: "Closed",
    helpITicketHebrew: "סגור",
    helpITicketSpanish: "Cerrado",
  },

  "status.rejected": {
    helpITicketEnglish: "Rejected",
    helpITicketHebrew: "נדחה",
    helpITicketSpanish: "Rechazado",
  },
  Status_Rejected: {
    helpITicketEnglish: "Rejected",
    helpITicketHebrew: "נדחה",
    helpITicketSpanish: "Rechazado",
  },

  "list.sortBy": {
    helpITicketEnglish: "Sort by {0}",
    helpITicketHebrew: "מיון לפי {0}",
    helpITicketSpanish: "Ordenar por {0}",
  },
  List_SortBy: {
    helpITicketEnglish: "Sort by {0}",
    helpITicketHebrew: "מיון לפי {0}",
    helpITicketSpanish: "Ordenar por {0}",
  },

  "list.noMatchingTickets": {
    helpITicketEnglish: "No matching tickets found.",
    helpITicketHebrew: "לא נמצאו פניות תואמות.",
    helpITicketSpanish: "No se encontraron tickets coincidentes.",
  },
  List_NoMatchingTickets: {
    helpITicketEnglish: "No matching tickets found.",
    helpITicketHebrew: "לא נמצאו פניות תואמות.",
    helpITicketSpanish: "No se encontraron tickets coincidentes.",
  },

  "columns.ticket": {
    helpITicketEnglish: "Ticket",
    helpITicketHebrew: "פנייה",
    helpITicketSpanish: "Ticket",
  },
  Columns_Ticket: {
    helpITicketEnglish: "Ticket",
    helpITicketHebrew: "פנייה",
    helpITicketSpanish: "Ticket",
  },
  ticket: {
    helpITicketEnglish: "Ticket",
    helpITicketHebrew: "פנייה",
    helpITicketSpanish: "Ticket",
  },

  "columns.id": {
    helpITicketEnglish: "ID",
    helpITicketHebrew: "מזהה",
    helpITicketSpanish: "ID",
  },
  Columns_ID: {
    helpITicketEnglish: "ID",
    helpITicketHebrew: "מזהה",
    helpITicketSpanish: "ID",
  },
  id: {
    helpITicketEnglish: "ID",
    helpITicketHebrew: "מזהה",
    helpITicketSpanish: "ID",
  },

  "columns.requester": {
    helpITicketEnglish: "Requester",
    helpITicketHebrew: "מבקש",
    helpITicketSpanish: "Solicitante",
  },
  Columns_Requester: {
    helpITicketEnglish: "Requester",
    helpITicketHebrew: "מבקש",
    helpITicketSpanish: "Solicitante",
  },
  requester: {
    helpITicketEnglish: "Requester",
    helpITicketHebrew: "מבקש",
    helpITicketSpanish: "Solicitante",
  },

  "columns.status": {
    helpITicketEnglish: "Status",
    helpITicketHebrew: "סטטוס",
    helpITicketSpanish: "Estado",
  },
  Columns_Status: {
    helpITicketEnglish: "Status",
    helpITicketHebrew: "סטטוס",
    helpITicketSpanish: "Estado",
  },
  status: {
    helpITicketEnglish: "Status",
    helpITicketHebrew: "סטטוס",
    helpITicketSpanish: "Estado",
  },

  "columns.classification": {
    helpITicketEnglish: "Classification",
    helpITicketHebrew: "סיווג",
    helpITicketSpanish: "Clasificación",
  },
  Columns_Classification: {
    helpITicketEnglish: "Classification",
    helpITicketHebrew: "סיווג",
    helpITicketSpanish: "Clasificación",
  },
  classification: {
    helpITicketEnglish: "Classification",
    helpITicketHebrew: "סיווג",
    helpITicketSpanish: "Clasificación",
  },

  "columns.category": {
    helpITicketEnglish: "Category",
    helpITicketHebrew: "קטגוריה",
    helpITicketSpanish: "Categoría",
  },
  Columns_Category: {
    helpITicketEnglish: "Category",
    helpITicketHebrew: "קטגוריה",
    helpITicketSpanish: "Categoría",
  },
  category: {
    helpITicketEnglish: "Category",
    helpITicketHebrew: "קטגוריה",
    helpITicketSpanish: "Categoría",
  },

  "columns.assignee": {
    helpITicketEnglish: "Assignee",
    helpITicketHebrew: "מטפל",
    helpITicketSpanish: "Asignado a",
  },
  Columns_Assignee: {
    helpITicketEnglish: "Assignee",
    helpITicketHebrew: "מטפל",
    helpITicketSpanish: "Asignado a",
  },
  assignee: {
    helpITicketEnglish: "Assignee",
    helpITicketHebrew: "מטפל",
    helpITicketSpanish: "Asignado a",
  },

  "columns.dueDate": {
    helpITicketEnglish: "Due Date",
    helpITicketHebrew: "תאריך יעד",
    helpITicketSpanish: "Fecha de vencimiento",
  },
  Columns_DueDate: {
    helpITicketEnglish: "Due Date",
    helpITicketHebrew: "תאריך יעד",
    helpITicketSpanish: "Fecha de vencimiento",
  },
  dueDate: {
    helpITicketEnglish: "Due Date",
    helpITicketHebrew: "תאריך יעד",
    helpITicketSpanish: "Fecha de vencimiento",
  },

  "columns.startDate": {
    helpITicketEnglish: "Start Date",
    helpITicketHebrew: "תאריך התחלה",
    helpITicketSpanish: "Fecha de inicio",
  },
  Columns_StartDate: {
    helpITicketEnglish: "Start Date",
    helpITicketHebrew: "תאריך התחלה",
    helpITicketSpanish: "Fecha de inicio",
  },
  startDate: {
    helpITicketEnglish: "Start Date",
    helpITicketHebrew: "תאריך התחלה",
    helpITicketSpanish: "Fecha de inicio",
  },

  "columns.created": {
    helpITicketEnglish: "Created",
    helpITicketHebrew: "נוצר",
    helpITicketSpanish: "Creado",
  },
  Columns_Created: {
    helpITicketEnglish: "Created",
    helpITicketHebrew: "נוצר",
    helpITicketSpanish: "Creado",
  },
  created: {
    helpITicketEnglish: "Created",
    helpITicketHebrew: "נוצר",
    helpITicketSpanish: "Creado",
  },

  "columns.modified": {
    helpITicketEnglish: "Modified",
    helpITicketHebrew: "שונה",
    helpITicketSpanish: "Modificado",
  },
  Columns_Modified: {
    helpITicketEnglish: "Modified",
    helpITicketHebrew: "שונה",
    helpITicketSpanish: "Modificado",
  },
  modified: {
    helpITicketEnglish: "Modified",
    helpITicketHebrew: "שונה",
    helpITicketSpanish: "Modificado",
  },

  "columns.platform": {
    helpITicketEnglish: "Platform",
    helpITicketHebrew: "פלטפורמה",
    helpITicketSpanish: "Plataforma",
  },
  Columns_Platform: {
    helpITicketEnglish: "Platform",
    helpITicketHebrew: "פלטפורמה",
    helpITicketSpanish: "Plataforma",
  },
  platform: {
    helpITicketEnglish: "Platform",
    helpITicketHebrew: "פלטפורמה",
    helpITicketSpanish: "Plataforma",
  },

  "columns.requestType": {
    helpITicketEnglish: "Request Type",
    helpITicketHebrew: "סוג פנייה",
    helpITicketSpanish: "Tipo de solicitud",
  },
  Columns_RequestType: {
    helpITicketEnglish: "Request Type",
    helpITicketHebrew: "סוג פנייה",
    helpITicketSpanish: "Tipo de solicitud",
  },
  requestType: {
    helpITicketEnglish: "Request Type",
    helpITicketHebrew: "סוג פנייה",
    helpITicketSpanish: "Tipo de solicitud",
  },

  "columns.team": {
    helpITicketEnglish: "Team",
    helpITicketHebrew: "צוות",
    helpITicketSpanish: "Equipo",
  },
  Columns_Team: {
    helpITicketEnglish: "Team",
    helpITicketHebrew: "צוות",
    helpITicketSpanish: "Equipo",
  },
  team: {
    helpITicketEnglish: "Team",
    helpITicketHebrew: "צוות",
    helpITicketSpanish: "Equipo",
  },

  "columns.critical": {
    helpITicketEnglish: "Critical",
    helpITicketHebrew: "קריטי",
    helpITicketSpanish: "Crítico",
  },
  Columns_Critical: {
    helpITicketEnglish: "Critical",
    helpITicketHebrew: "קריטי",
    helpITicketSpanish: "Crítico",
  },
  critical: {
    helpITicketEnglish: "Critical",
    helpITicketHebrew: "קריטי",
    helpITicketSpanish: "Crítico",
  },

  "columns.notifyRequester": {
    helpITicketEnglish: "Notify Requester",
    helpITicketHebrew: "עדכן מבקש",
    helpITicketSpanish: "Notificar al solicitante",
  },
  Columns_NotifyRequester: {
    helpITicketEnglish: "Notify Requester",
    helpITicketHebrew: "עדכן מבקש",
    helpITicketSpanish: "Notificar al solicitante",
  },
  notifyRequester: {
    helpITicketEnglish: "Notify Requester",
    helpITicketHebrew: "עדכן מבקש",
    helpITicketSpanish: "Notificar al solicitante",
  },

  "columns.description": {
    helpITicketEnglish: "Description",
    helpITicketHebrew: "תיאור",
    helpITicketSpanish: "Descripción",
  },
  Columns_Description: {
    helpITicketEnglish: "Description",
    helpITicketHebrew: "תיאור",
    helpITicketSpanish: "Descripción",
  },
  description: {
    helpITicketEnglish: "Description",
    helpITicketHebrew: "תיאור",
    helpITicketSpanish: "Descripción",
  },

  "columns.rejectReason": {
    helpITicketEnglish: "Reject Reason",
    helpITicketHebrew: "סיבת דחייה",
    helpITicketSpanish: "Motivo de rechazo",
  },
  Columns_RejectReason: {
    helpITicketEnglish: "Reject Reason",
    helpITicketHebrew: "סיבת דחייה",
    helpITicketSpanish: "Motivo de rechazo",
  },
  rejectReason: {
    helpITicketEnglish: "Reject Reason",
    helpITicketHebrew: "סיבת דחייה",
    helpITicketSpanish: "Motivo de rechazo",
  },

  "values.request": {
    helpITicketEnglish: "Request",
    helpITicketHebrew: "בקשה",
    helpITicketSpanish: "Solicitud",
  },
  Request: {
    helpITicketEnglish: "Request",
    helpITicketHebrew: "בקשה",
    helpITicketSpanish: "Solicitud",
  },
  Values_Request: {
    helpITicketEnglish: "Request",
    helpITicketHebrew: "בקשה",
    helpITicketSpanish: "Solicitud",
  },

  "values.issue": {
    helpITicketEnglish: "Issue",
    helpITicketHebrew: "תקלה",
    helpITicketSpanish: "Incidencia",
  },
  Issue: {
    helpITicketEnglish: "Issue",
    helpITicketHebrew: "תקלה",
    helpITicketSpanish: "Incidencia",
  },
  Values_Issue: {
    helpITicketEnglish: "Issue",
    helpITicketHebrew: "תקלה",
    helpITicketSpanish: "Incidencia",
  },

  "values.fault": {
    helpITicketEnglish: "Fault",
    helpITicketHebrew: "תקלה",
    helpITicketSpanish: "Fallo",
  },
  Fault: {
    helpITicketEnglish: "Fault",
    helpITicketHebrew: "תקלה",
    helpITicketSpanish: "Fallo",
  },
  Values_Fault: {
    helpITicketEnglish: "Fault",
    helpITicketHebrew: "תקלה",
    helpITicketSpanish: "Fallo",
  },

  "values.serviceRequest": {
    helpITicketEnglish: "Service Request",
    helpITicketHebrew: "בקשת שירות",
    helpITicketSpanish: "Solicitud de servicio",
  },
  "Service Request": {
    helpITicketEnglish: "Service Request",
    helpITicketHebrew: "בקשת שירות",
    helpITicketSpanish: "Solicitud de servicio",
  },
  Values_ServiceRequest: {
    helpITicketEnglish: "Service Request",
    helpITicketHebrew: "בקשת שירות",
    helpITicketSpanish: "Solicitud de servicio",
  },

  "values.support": {
    helpITicketEnglish: "Support",
    helpITicketHebrew: "תמיכה",
    helpITicketSpanish: "Soporte",
  },
  Support: {
    helpITicketEnglish: "Support",
    helpITicketHebrew: "תמיכה",
    helpITicketSpanish: "Soporte",
  },
  Values_Support: {
    helpITicketEnglish: "Support",
    helpITicketHebrew: "תמיכה",
    helpITicketSpanish: "Soporte",
  },

  "values.yes": {
    helpITicketEnglish: "Yes",
    helpITicketHebrew: "כן",
    helpITicketSpanish: "Sí",
  },
  Values_Yes: {
    helpITicketEnglish: "Yes",
    helpITicketHebrew: "כן",
    helpITicketSpanish: "Sí",
  },

  "values.no": {
    helpITicketEnglish: "No",
    helpITicketHebrew: "לא",
    helpITicketSpanish: "No",
  },
  Values_No: {
    helpITicketEnglish: "No",
    helpITicketHebrew: "לא",
    helpITicketSpanish: "No",
  },

  "row.criticalTicket": {
    helpITicketEnglish: "Critical ticket",
    helpITicketHebrew: "פנייה קריטית",
    helpITicketSpanish: "Ticket crítico",
  },
  Row_CriticalTicket: {
    helpITicketEnglish: "Critical ticket",
    helpITicketHebrew: "פנייה קריטית",
    helpITicketSpanish: "Ticket crítico",
  },

  "row.unassigned": {
    helpITicketEnglish: "— Unassigned —",
    helpITicketHebrew: "— לא משויך —",
    helpITicketSpanish: "— Sin asignar —",
  },
  Row_Unassigned: {
    helpITicketEnglish: "— Unassigned —",
    helpITicketHebrew: "— לא משויך —",
    helpITicketSpanish: "— Sin asignar —",
  },

  "row.generalCategory": {
    helpITicketEnglish: "General",
    helpITicketHebrew: "כללי",
    helpITicketSpanish: "General",
  },
  Row_GeneralCategory: {
    helpITicketEnglish: "General",
    helpITicketHebrew: "כללי",
    helpITicketSpanish: "General",
  },

  "row.week": {
    helpITicketEnglish: "Week",
    helpITicketHebrew: "שבוע",
    helpITicketSpanish: "Semana",
  },
  Row_Week: {
    helpITicketEnglish: "Week",
    helpITicketHebrew: "שבוע",
    helpITicketSpanish: "Semana",
  },

  "row.yes": {
    helpITicketEnglish: "Yes",
    helpITicketHebrew: "כן",
    helpITicketSpanish: "Sí",
  },
  Row_Yes: {
    helpITicketEnglish: "Yes",
    helpITicketHebrew: "כן",
    helpITicketSpanish: "Sí",
  },

  "row.no": {
    helpITicketEnglish: "No",
    helpITicketHebrew: "לא",
    helpITicketSpanish: "No",
  },
  Row_No: {
    helpITicketEnglish: "No",
    helpITicketHebrew: "לא",
    helpITicketSpanish: "No",
  },

  "drawer.ticketDetailsAria": {
    helpITicketEnglish: "Ticket details",
    helpITicketHebrew: "פרטי פנייה",
    helpITicketSpanish: "Detalles del ticket",
  },
  Drawer_TicketDetailsAria: {
    helpITicketEnglish: "Ticket details",
    helpITicketHebrew: "פרטי פנייה",
    helpITicketSpanish: "Detalles del ticket",
  },

  "drawer.requesterLabel": {
    helpITicketEnglish: "Requester:",
    helpITicketHebrew: "מבקש:",
    helpITicketSpanish: "Solicitante:",
  },
  Drawer_RequesterLabel: {
    helpITicketEnglish: "Requester:",
    helpITicketHebrew: "מבקש:",
    helpITicketSpanish: "Solicitante:",
  },

  "drawer.createdLabel": {
    helpITicketEnglish: "Created:",
    helpITicketHebrew: "נוצר:",
    helpITicketSpanish: "Creado:",
  },
  Drawer_CreatedLabel: {
    helpITicketEnglish: "Created:",
    helpITicketHebrew: "נוצר:",
    helpITicketSpanish: "Creado:",
  },

  "drawer.classificationLabel": {
    helpITicketEnglish: "Classification:",
    helpITicketHebrew: "סיווג:",
    helpITicketSpanish: "Clasificación:",
  },
  Drawer_ClassificationLabel: {
    helpITicketEnglish: "Classification:",
    helpITicketHebrew: "סיווג:",
    helpITicketSpanish: "Clasificación:",
  },

  "drawer.criticalBanner": {
    helpITicketEnglish: "Critical ticket — requires immediate attention",
    helpITicketHebrew: "פנייה קריטית — דורשת טיפול מיידי",
    helpITicketSpanish: "Ticket crítico — requiere atención inmediata",
  },
  Drawer_CriticalBanner: {
    helpITicketEnglish: "Critical ticket — requires immediate attention",
    helpITicketHebrew: "פנייה קריטית — דורשת טיפול מיידי",
    helpITicketSpanish: "Ticket crítico — requiere atención inmediata",
  },

  "drawer.teamLabel": {
    helpITicketEnglish: "Team",
    helpITicketHebrew: "צוות",
    helpITicketSpanish: "Equipo",
  },
  Drawer_TeamLabel: {
    helpITicketEnglish: "Team",
    helpITicketHebrew: "צוות",
    helpITicketSpanish: "Equipo",
  },

  "drawer.statusLabel": {
    helpITicketEnglish: "Status",
    helpITicketHebrew: "סטטוס",
    helpITicketSpanish: "Estado",
  },
  Drawer_StatusLabel: {
    helpITicketEnglish: "Status",
    helpITicketHebrew: "סטטוס",
    helpITicketSpanish: "Estado",
  },

  "drawer.assigneeLabel": {
    helpITicketEnglish: "Assignee",
    helpITicketHebrew: "מטפל",
    helpITicketSpanish: "Asignado a",
  },
  Drawer_AssigneeLabel: {
    helpITicketEnglish: "Assignee",
    helpITicketHebrew: "מטפל",
    helpITicketSpanish: "Asignado a",
  },

  "drawer.assigneeLoading": {
    helpITicketEnglish: "(Loading...)",
    helpITicketHebrew: "(טוען...)",
    helpITicketSpanish: "(Cargando...)",
  },
  Drawer_AssigneeLoading: {
    helpITicketEnglish: "(Loading...)",
    helpITicketHebrew: "(טוען...)",
    helpITicketSpanish: "(Cargando...)",
  },

  "drawer.unassignedOption": {
    helpITicketEnglish: "— Unassigned —",
    helpITicketHebrew: "— לא משויך —",
    helpITicketSpanish: "— Sin asignar —",
  },
  Drawer_UnassignedOption: {
    helpITicketEnglish: "— Unassigned —",
    helpITicketHebrew: "— לא משויך —",
    helpITicketSpanish: "— Sin asignar —",
  },

  "drawer.assignToMeBtn": {
    helpITicketEnglish: "Assign to me",
    helpITicketHebrew: "שייך אליי",
    helpITicketSpanish: "Asignar a mí",
  },
  Drawer_AssignToMeBtn: {
    helpITicketEnglish: "Assign to me",
    helpITicketHebrew: "שייך אליי",
    helpITicketSpanish: "Asignar a mí",
  },

  "drawer.returnToInProgressBtn": {
    helpITicketEnglish: "Return to In Progress",
    helpITicketHebrew: "החזר לטיפול",
    helpITicketSpanish: "Volver a En progreso",
  },
  Drawer_ReturnToInProgressBtn: {
    helpITicketEnglish: "Return to In Progress",
    helpITicketHebrew: "החזר לטיפול",
    helpITicketSpanish: "Volver a En progreso",
  },

  "drawer.rejectReasonLabel": {
    helpITicketEnglish: "Reject reason",
    helpITicketHebrew: "סיבת דחייה",
    helpITicketSpanish: "Motivo de rechazo",
  },
  Drawer_RejectReasonLabel: {
    helpITicketEnglish: "Reject reason",
    helpITicketHebrew: "סיבת דחייה",
    helpITicketSpanish: "Motivo de rechazo",
  },

  "drawer.rejectReasonPlaceholder": {
    helpITicketEnglish: "Why is this ticket being rejected?",
    helpITicketHebrew: "מדוע פנייה זו נדחית?",
    helpITicketSpanish: "¿Por qué se rechaza este ticket?",
  },
  Drawer_RejectReasonPlaceholder: {
    helpITicketEnglish: "Why is this ticket being rejected?",
    helpITicketHebrew: "מדוע פנייה זו נדחית?",
    helpITicketSpanish: "¿Por qué se rechaza este ticket?",
  },

  "drawer.startDateLabel": {
    helpITicketEnglish: "Start Date",
    helpITicketHebrew: "תאריך התחלה",
    helpITicketSpanish: "Fecha de inicio",
  },
  Drawer_StartDateLabel: {
    helpITicketEnglish: "Start Date",
    helpITicketHebrew: "תאריך התחלה",
    helpITicketSpanish: "Fecha de inicio",
  },

  "drawer.dueDateLabel": {
    helpITicketEnglish: "Due Date",
    helpITicketHebrew: "תאריך יעד",
    helpITicketSpanish: "Fecha de vencimiento",
  },
  Drawer_DueDateLabel: {
    helpITicketEnglish: "Due Date",
    helpITicketHebrew: "תאריך יעד",
    helpITicketSpanish: "Fecha de vencimiento",
  },

  "drawer.optionsLabel": {
    helpITicketEnglish: "Options",
    helpITicketHebrew: "אפשרויות",
    helpITicketSpanish: "Opciones",
  },
  Drawer_OptionsLabel: {
    helpITicketEnglish: "Options",
    helpITicketHebrew: "אפשרויות",
    helpITicketSpanish: "Opciones",
  },

  "drawer.criticalOption": {
    helpITicketEnglish: "Critical \\ Outage",
    helpITicketHebrew: "קריטי \\ תקלה משביתה",
    helpITicketSpanish: "Crítico \\ Interrupción",
  },
  Drawer_CriticalOption: {
    helpITicketEnglish: "Critical \\ Outage",
    helpITicketHebrew: "קריטי \\ תקלה משביתה",
    helpITicketSpanish: "Crítico \\ Interrupción",
  },

  "drawer.notifyOption": {
    helpITicketEnglish: "Notify on treatment start",
    helpITicketHebrew: "עדכן בתחילת טיפול",
    helpITicketSpanish: "Notificar al iniciar tratamiento",
  },
  Drawer_NotifyOption: {
    helpITicketEnglish: "Notify on treatment start",
    helpITicketHebrew: "עדכן בתחילת טיפול",
    helpITicketSpanish: "Notificar al iniciar tratamiento",
  },

  "drawer.titleLabel": {
    helpITicketEnglish: "Title",
    helpITicketHebrew: "נושא",
    helpITicketSpanish: "Título",
  },
  Drawer_TitleLabel: {
    helpITicketEnglish: "Title",
    helpITicketHebrew: "נושא",
    helpITicketSpanish: "Título",
  },

  "drawer.titlePlaceholder": {
    helpITicketEnglish: "Update ticket title...",
    helpITicketHebrew: "עדכון נושא הפנייה...",
    helpITicketSpanish: "Actualizar título del ticket...",
  },
  Drawer_TitlePlaceholder: {
    helpITicketEnglish: "Update ticket title...",
    helpITicketHebrew: "עדכון נושא הפנייה...",
    helpITicketSpanish: "Actualizar título del ticket...",
  },

  "drawer.descriptionLabel": {
    helpITicketEnglish: "Description",
    helpITicketHebrew: "תיאור",
    helpITicketSpanish: "Descripción",
  },
  Drawer_DescriptionLabel: {
    helpITicketEnglish: "Description",
    helpITicketHebrew: "תיאור",
    helpITicketSpanish: "Descripción",
  },

  "drawer.descriptionPlaceholder": {
    helpITicketEnglish: "Add or update description...",
    helpITicketHebrew: "הוסף או עדכן תיאור...",
    helpITicketSpanish: "Añadir o actualizar descripción...",
  },
  Drawer_DescriptionPlaceholder: {
    helpITicketEnglish: "Add or update description...",
    helpITicketHebrew: "הוסף או עדכן תיאור...",
    helpITicketSpanish: "Añadir o actualizar descripción...",
  },

  "drawer.attachmentsLabel": {
    helpITicketEnglish: "Attachments",
    helpITicketHebrew: "קבצים מצורפים",
    helpITicketSpanish: "Adjuntos",
  },
  Drawer_AttachmentsLabel: {
    helpITicketEnglish: "Attachments",
    helpITicketHebrew: "קבצים מצורפים",
    helpITicketSpanish: "Adjuntos",
  },

  "drawer.noAttachments": {
    helpITicketEnglish: "No attachments.",
    helpITicketHebrew: "אין קבצים מצורפים.",
    helpITicketSpanish: "Sin adjuntos.",
  },
  Drawer_NoAttachments: {
    helpITicketEnglish: "No attachments.",
    helpITicketHebrew: "אין קבצים מצורפים.",
    helpITicketSpanish: "Sin adjuntos.",
  },

  "drawer.attachFileBtn": {
    helpITicketEnglish: "Attach file",
    helpITicketHebrew: "צרף קובץ",
    helpITicketSpanish: "Adjuntar archivo",
  },
  Drawer_AttachFileBtn: {
    helpITicketEnglish: "Attach file",
    helpITicketHebrew: "צרף קובץ",
    helpITicketSpanish: "Adjuntar archivo",
  },

  "drawer.timelineLabel": {
    helpITicketEnglish: "Timeline",
    helpITicketHebrew: "ציר זמן",
    helpITicketSpanish: "Historial",
  },
  Drawer_TimelineLabel: {
    helpITicketEnglish: "Timeline",
    helpITicketHebrew: "ציר זמן",
    helpITicketSpanish: "Historial",
  },

  "drawer.loadingTimeline": {
    helpITicketEnglish: "Loading timeline...",
    helpITicketHebrew: "טוען ציר זמן...",
    helpITicketSpanish: "Cargando historial...",
  },
  Drawer_LoadingTimeline: {
    helpITicketEnglish: "Loading timeline...",
    helpITicketHebrew: "טוען ציר זמן...",
    helpITicketSpanish: "Cargando historial...",
  },

  "drawer.noHistory": {
    helpITicketEnglish: "No history entries.",
    helpITicketHebrew: "אין רישומי היסטוריה.",
    helpITicketSpanish: "Sin entradas de historial.",
  },
  Drawer_NoHistory: {
    helpITicketEnglish: "No history entries.",
    helpITicketHebrew: "אין רישומי היסטוריה.",
    helpITicketSpanish: "Sin entradas de historial.",
  },

  "drawer.discussionLabel": {
    helpITicketEnglish: "Discussion",
    helpITicketHebrew: "דיון",
    helpITicketSpanish: "Discusión",
  },
  Drawer_DiscussionLabel: {
    helpITicketEnglish: "Discussion",
    helpITicketHebrew: "דיון",
    helpITicketSpanish: "Discusión",
  },

  "drawer.loadingComments": {
    helpITicketEnglish: "Loading comments...",
    helpITicketHebrew: "טוען תגובות...",
    helpITicketSpanish: "Cargando comentarios...",
  },
  Drawer_LoadingComments: {
    helpITicketEnglish: "Loading comments...",
    helpITicketHebrew: "טוען תגובות...",
    helpITicketSpanish: "Cargando comentarios...",
  },

  "drawer.noComments": {
    helpITicketEnglish: "No comments yet — be the first to reply.",
    helpITicketHebrew: "אין תגובות עדיין — היה הראשון להגיב.",
    helpITicketSpanish: "Aún no hay comentarios: sea el primero en responder.",
  },
  Drawer_NoComments: {
    helpITicketEnglish: "No comments yet — be the first to reply.",
    helpITicketHebrew: "אין תגובות עדיין — היה הראשון להגיב.",
    helpITicketSpanish: "Aún no hay comentarios: sea el primero en responder.",
  },

  "drawer.addCommentPlaceholder": {
    helpITicketEnglish: "Add a comment or update...",
    helpITicketHebrew: "הוסף תגובה או עדכון...",
    helpITicketSpanish: "Añadir un comentario o actualización...",
  },
  Drawer_AddCommentPlaceholder: {
    helpITicketEnglish: "Add a comment or update...",
    helpITicketHebrew: "הוסף תגובה או עדכון...",
    helpITicketSpanish: "Añadir un comentario o actualización...",
  },

  "drawer.closeBtn": {
    helpITicketEnglish: "Close",
    helpITicketHebrew: "סגור",
    helpITicketSpanish: "Cerrar",
  },
  Drawer_CloseBtn: {
    helpITicketEnglish: "Close",
    helpITicketHebrew: "סגור",
    helpITicketSpanish: "Cerrar",
  },

  "drawer.saveChangesBtn": {
    helpITicketEnglish: "Save Changes",
    helpITicketHebrew: "שמור שינויים",
    helpITicketSpanish: "Guardar cambios",
  },
  Drawer_SaveChangesBtn: {
    helpITicketEnglish: "Save Changes",
    helpITicketHebrew: "שמור שינויים",
    helpITicketSpanish: "Guardar cambios",
  },
  "drawer.submitBtn": {
    helpITicketEnglish: "Submit",
    helpITicketHebrew: "שלח",
    helpITicketSpanish: "Enviar",
  },
  Drawer_SubmitBtn: {
    helpITicketEnglish: "Submit",
    helpITicketHebrew: "שלח",
    helpITicketSpanish: "Enviar",
  },
  Submit: {
    helpITicketEnglish: "Submit",
    helpITicketHebrew: "שלח",
    helpITicketSpanish: "Enviar",
  },
  submit: {
    helpITicketEnglish: "Submit",
    helpITicketHebrew: "שלח",
    helpITicketSpanish: "Enviar",
  },

  "drawer.selectOptionPrefix": {
    helpITicketEnglish: "-- Select {0} --",
    helpITicketHebrew: "-- בחר {0} --",
    helpITicketSpanish: "-- Seleccionar {0} --",
  },
  Drawer_SelectOptionPrefix: {
    helpITicketEnglish: "-- Select {0} --",
    helpITicketHebrew: "-- בחר {0} --",
    helpITicketSpanish: "-- Seleccionar {0} --",
  },

  "drawer.reassignBtn": {
    helpITicketEnglish: "ReAssign",
    helpITicketHebrew: "שיוך מחדש",
    helpITicketSpanish: "Reasignar",
  },
  Drawer_ReassignBtn: {
    helpITicketEnglish: "ReAssign",
    helpITicketHebrew: "שיוך מחדש",
    helpITicketSpanish: "Reasignar",
  },

  "drawer.faultDescriptionLabel": {
    helpITicketEnglish: "Fault Description",
    helpITicketHebrew: "תיאור תקלה",
    helpITicketSpanish: "Descripción del fallo",
  },
  Drawer_FaultDescriptionLabel: {
    helpITicketEnglish: "Fault Description",
    helpITicketHebrew: "תיאור תקלה",
    helpITicketSpanish: "Descripción del fallo",
  },

  "drawer.faultDescReadonly": {
    helpITicketEnglish: "Recorded diagnostic and resolution details",
    helpITicketHebrew: "פרטי אבחון ופתרון שנרשמו",
    helpITicketSpanish: "Detalles de diagnóstico y resolución registrados",
  },
  Drawer_FaultDescReadonly: {
    helpITicketEnglish: "Recorded diagnostic and resolution details",
    helpITicketHebrew: "פרטי אבחון ופתרון שנרשמו",
    helpITicketSpanish: "Detalles de diagnóstico y resolución registrados",
  },

  "drawer.faultDescEditable": {
    helpITicketEnglish: "Describe the fault, diagnosis, and work performed",
    helpITicketHebrew: "תאר את התקלה, האבחון והעבודה שבוצעה",
    helpITicketSpanish: "Describa el fallo, diagnóstico y trabajo realizado",
  },
  Drawer_FaultDescEditable: {
    helpITicketEnglish: "Describe the fault, diagnosis, and work performed",
    helpITicketHebrew: "תאר את התקלה, האבחון והעבודה שבוצעה",
    helpITicketSpanish: "Describa el fallo, diagnóstico y trabajo realizado",
  },

  "drawer.readonlyBadge": {
    helpITicketEnglish: "Read only",
    helpITicketHebrew: "לקריאה בלבד",
    helpITicketSpanish: "Solo lectura",
  },
  Drawer_ReadonlyBadge: {
    helpITicketEnglish: "Read only",
    helpITicketHebrew: "לקריאה בלבד",
    helpITicketSpanish: "Solo lectura",
  },

  "drawer.editableBadge": {
    helpITicketEnglish: "Editable",
    helpITicketHebrew: "ניתן לעריכה",
    helpITicketSpanish: "Editable",
  },
  Drawer_EditableBadge: {
    helpITicketEnglish: "Editable",
    helpITicketHebrew: "ניתן לעריכה",
    helpITicketSpanish: "Editable",
  },

  "drawer.noFaultDesc": {
    helpITicketEnglish: "No fault description has been provided.",
    helpITicketHebrew: "לא סופק תיאור תקלה.",
    helpITicketSpanish: "No se ha proporcionado descripción del fallo.",
  },
  Drawer_NoFaultDesc: {
    helpITicketEnglish: "No fault description has been provided.",
    helpITicketHebrew: "לא סופק תיאור תקלה.",
    helpITicketSpanish: "No se ha proporcionado descripción del fallo.",
  },

  "drawer.faultDescFootReadonly": {
    helpITicketEnglish:
      "Only the assigned user can update this section while the ticket is In Progress.",
    helpITicketHebrew: "רק המשתמש המשויך יכול לעדכן חלק זה כאשר הפנייה בטיפול.",
    helpITicketSpanish:
      "Solo el usuario asignado puede actualizar esta sección mientras el ticket esté en progreso.",
  },
  Drawer_FaultDescFootReadonly: {
    helpITicketEnglish:
      "Only the assigned user can update this section while the ticket is In Progress.",
    helpITicketHebrew: "רק המשתמש המשויך יכול לעדכן חלק זה כאשר הפנייה בטיפול.",
    helpITicketSpanish:
      "Solo el usuario asignado puede actualizar esta sección mientras el ticket esté en progreso.",
  },

  "drawer.faultDescFootEditable": {
    helpITicketEnglish:
      "Use formatting to make diagnostic steps and outcomes easy to scan.",
    helpITicketHebrew:
      "השתמש בעיצוב כדי להפוך את שלבי האבחון והתוצאות לקלים לסריקה.",
    helpITicketSpanish:
      "Use formato para que los pasos de diagnóstico y los resultados sean fáciles de escanear.",
  },
  Drawer_FaultDescFootEditable: {
    helpITicketEnglish:
      "Use formatting to make diagnostic steps and outcomes easy to scan.",
    helpITicketHebrew:
      "השתמש בעיצוב כדי להפוך את שלבי האבחון והתוצאות לקלים לסריקה.",
    helpITicketSpanish:
      "Use formato para que los pasos de diagnóstico y los resultados sean fáciles de escanear.",
  },

  "drawer.charCount": {
    helpITicketEnglish: "characters",
    helpITicketHebrew: "תווים",
    helpITicketSpanish: "caracteres",
  },
  Drawer_CharCount: {
    helpITicketEnglish: "characters",
    helpITicketHebrew: "תווים",
    helpITicketSpanish: "caracteres",
  },

  Title: {
    helpITicketEnglish: "Title",
    helpITicketHebrew: "נושא",
    helpITicketSpanish: "Título",
  },
  Description: {
    helpITicketEnglish: "Description",
    helpITicketHebrew: "תיאור",
    helpITicketSpanish: "Descripción",
  },
  "Start Date": {
    helpITicketEnglish: "Start Date",
    helpITicketHebrew: "תאריך התחלה",
    helpITicketSpanish: "Fecha de inicio",
  },
  "Due Date": {
    helpITicketEnglish: "Due Date",
    helpITicketHebrew: "תאריך יעד",
    helpITicketSpanish: "Fecha de vencimiento",
  },
  "Critical \\ Outage": {
    helpITicketEnglish: "Critical \\ Outage",
    helpITicketHebrew: "קריטי \\ תקלה משביתה",
    helpITicketSpanish: "Crítico \\ Interrupción",
  },
  "Critical / Outage": {
    helpITicketEnglish: "Critical / Outage",
    helpITicketHebrew: "קריטי \\ תקלה משביתה",
    helpITicketSpanish: "Crítico \\ Interrupción",
  },
  "Update me when treatment starts": {
    helpITicketEnglish: "Update me when treatment starts",
    helpITicketHebrew: "עדכן אותי בתחילת הטיפול",
    helpITicketSpanish: "Notificarme al iniciar el tratamiento",
  },
  "Notify on treatment start": {
    helpITicketEnglish: "Notify on treatment start",
    helpITicketHebrew: "עדכן בתחילת טיפול",
    helpITicketSpanish: "Notificar al iniciar tratamiento",
  },
  "Request Type": {
    helpITicketEnglish: "Request Type",
    helpITicketHebrew: "סוג פנייה",
    helpITicketSpanish: "Tipo de solicitud",
  },
  Category: {
    helpITicketEnglish: "Category",
    helpITicketHebrew: "קטגוריה",
    helpITicketSpanish: "Categoría",
  },
  Platform: {
    helpITicketEnglish: "Platform",
    helpITicketHebrew: "פלטפורמה",
    helpITicketSpanish: "Plataforma",
  },
  Attachments: {
    helpITicketEnglish: "Attachments",
    helpITicketHebrew: "קבצים מצורפים",
    helpITicketSpanish: "Adjuntos",
  },
  "Fault Description": {
    helpITicketEnglish: "Fault Description",
    helpITicketHebrew: "תיאור תקלה",
    helpITicketSpanish: "Descripción del fallo",
  },
  "Reject reason": {
    helpITicketEnglish: "Reject reason",
    helpITicketHebrew: "סיבת דחייה",
    helpITicketSpanish: "Motivo de rechazo",
  },

  "modal.newServiceTicket": {
    helpITicketEnglish: "New Service Ticket",
    helpITicketHebrew: "פניית שירות חדשה",
    helpITicketSpanish: "Nuevo ticket de servicio",
  },
  Modal_NewServiceTicket: {
    helpITicketEnglish: "New Service Ticket",
    helpITicketHebrew: "פניית שירות חדשה",
    helpITicketSpanish: "Nuevo ticket de servicio",
  },

  "modal.requestHeader": {
    helpITicketEnglish: "Request ID #{0} · Created by {1} · {2}",
    helpITicketHebrew: "מזהה פנייה #{0} · נוצר על ידי {1} · {2}",
    helpITicketSpanish: "ID de solicitud #{0} · Creado por {1} · {2}",
  },
  Modal_RequestHeader: {
    helpITicketEnglish: "Request ID #{0} · Created by {1} · {2}",
    helpITicketHebrew: "מזהה פנייה #{0} · נוצר על ידי {1} · {2}",
    helpITicketSpanish: "ID de solicitud #{0} · Creado por {1} · {2}",
  },

  "modal.classificationHeader": {
    helpITicketEnglish: "Classification: Request Type → Category → Platform",
    helpITicketHebrew: "סיווג: סוג פנייה ← קטגוריה ← פלטפורמה",
    helpITicketSpanish:
      "Clasificación: Tipo de solicitud → Categoría → Plataforma",
  },
  Modal_ClassificationHeader: {
    helpITicketEnglish: "Classification: Request Type → Category → Platform",
    helpITicketHebrew: "סיווג: סוג פנייה ← קטגוריה ← פלטפורמה",
    helpITicketSpanish:
      "Clasificación: Tipo de solicitud → Categoría → Plataforma",
  },

  "modal.requestTypeLabel": {
    helpITicketEnglish: "Request Type",
    helpITicketHebrew: "סוג פנייה",
    helpITicketSpanish: "Tipo de solicitud",
  },
  Modal_RequestTypeLabel: {
    helpITicketEnglish: "Request Type",
    helpITicketHebrew: "סוג פנייה",
    helpITicketSpanish: "Tipo de solicitud",
  },

  "modal.categoryLabel": {
    helpITicketEnglish: "Category",
    helpITicketHebrew: "קטגוריה",
    helpITicketSpanish: "Categoría",
  },
  Modal_CategoryLabel: {
    helpITicketEnglish: "Category",
    helpITicketHebrew: "קטגוריה",
    helpITicketSpanish: "Categoría",
  },

  "modal.platformLabel": {
    helpITicketEnglish: "Platform",
    helpITicketHebrew: "פלטפורמה",
    helpITicketSpanish: "Plataforma",
  },
  Modal_PlatformLabel: {
    helpITicketEnglish: "Platform",
    helpITicketHebrew: "פלטפורמה",
    helpITicketSpanish: "Plataforma",
  },

  "modal.selectPlaceholder": {
    helpITicketEnglish: "Select...",
    helpITicketHebrew: "בחר...",
    helpITicketSpanish: "Seleccionar...",
  },
  Modal_SelectPlaceholder: {
    helpITicketEnglish: "Select...",
    helpITicketHebrew: "בחר...",
    helpITicketSpanish: "Seleccionar...",
  },

  "modal.teamRoutingHint": {
    helpITicketEnglish: "Ticket will be routed to team:",
    helpITicketHebrew: "הפנייה תנותב לצוות:",
    helpITicketSpanish: "El ticket se enrutará al equipo:",
  },
  Modal_TeamRoutingHint: {
    helpITicketEnglish: "Ticket will be routed to team:",
    helpITicketHebrew: "הפנייה תנותב לצוות:",
    helpITicketSpanish: "El ticket se enrutará al equipo:",
  },

  "modal.titleLabel": {
    helpITicketEnglish: "Title",
    helpITicketHebrew: "נושא",
    helpITicketSpanish: "Título",
  },
  Modal_TitleLabel: {
    helpITicketEnglish: "Title",
    helpITicketHebrew: "נושא",
    helpITicketSpanish: "Título",
  },

  "modal.titlePlaceholder": {
    helpITicketEnglish: "A short, clear summary of the request",
    helpITicketHebrew: "תקציר קצר וברור של הבקשה",
    helpITicketSpanish: "Un resumen corto y claro de la solicitud",
  },
  Modal_TitlePlaceholder: {
    helpITicketEnglish: "A short, clear summary of the request",
    helpITicketHebrew: "תקציר קצר וברור של הבקשה",
    helpITicketSpanish: "Un resumen corto y claro de la solicitud",
  },

  "modal.descriptionLabel": {
    helpITicketEnglish: "Description",
    helpITicketHebrew: "תיאור",
    helpITicketSpanish: "Descripción",
  },
  Modal_DescriptionLabel: {
    helpITicketEnglish: "Description",
    helpITicketHebrew: "תיאור",
    helpITicketSpanish: "Descripción",
  },

  "modal.descriptionPlaceholder": {
    helpITicketEnglish:
      "What happened, when, and in which system? Please add screenshots as attachments.",
    helpITicketHebrew:
      "מה קרה, מתי, באיזו מערכת? אנא הוסף צילומי מסך כקבצים מצורפים.",
    helpITicketSpanish:
      "¿Qué sucedió, cuándo y en qué sistema? Añada capturas de pantalla.",
  },
  Modal_DescriptionPlaceholder: {
    helpITicketEnglish:
      "What happened, when, and in which system? Please add screenshots as attachments.",
    helpITicketHebrew:
      "מה קרה, מתי, באיזו מערכת? אנא הוסף צילומי מסך כקבצים מצורפים.",
    helpITicketSpanish:
      "¿Qué sucedió, cuándo y en qué sistema? Añada capturas de pantalla.",
  },

  "modal.startDateLabel": {
    helpITicketEnglish: "Start Date",
    helpITicketHebrew: "תאריך התחלה",
    helpITicketSpanish: "Fecha de inicio",
  },
  Modal_StartDateLabel: {
    helpITicketEnglish: "Start Date",
    helpITicketHebrew: "תאריך התחלה",
    helpITicketSpanish: "Fecha de inicio",
  },

  "modal.dueDateLabel": {
    helpITicketEnglish: "Due Date",
    helpITicketHebrew: "תאריך יעד",
    helpITicketSpanish: "Fecha de vencimiento",
  },
  Modal_DueDateLabel: {
    helpITicketEnglish: "Due Date",
    helpITicketHebrew: "תאריך יעד",
    helpITicketSpanish: "Fecha de vencimiento",
  },

  "modal.attachmentsLabel": {
    helpITicketEnglish: "Attachments",
    helpITicketHebrew: "קבצים מצורפים",
    helpITicketSpanish: "Adjuntos",
  },
  Modal_AttachmentsLabel: {
    helpITicketEnglish: "Attachments",
    helpITicketHebrew: "קבצים מצורפים",
    helpITicketSpanish: "Adjuntos",
  },

  "modal.dragFilesHere": {
    helpITicketEnglish: "Drag files here or ",
    helpITicketHebrew: "גרור קבצים לכאן או ",
    helpITicketSpanish: "Arrastre archivos aquí o ",
  },
  Modal_DragFilesHere: {
    helpITicketEnglish: "Drag files here or ",
    helpITicketHebrew: "גרור קבצים לכאן או ",
    helpITicketSpanish: "Arrastre archivos aquí o ",
  },

  "modal.browse": {
    helpITicketEnglish: "browse",
    helpITicketHebrew: "עיון",
    helpITicketSpanish: "examinar",
  },
  Modal_Browse: {
    helpITicketEnglish: "browse",
    helpITicketHebrew: "עיון",
    helpITicketSpanish: "examinar",
  },

  "modal.notifyLabel": {
    helpITicketEnglish: "Update me when treatment starts",
    helpITicketHebrew: "עדכן אותי בתחילת הטיפול",
    helpITicketSpanish: "Notificarme al iniciar el tratamiento",
  },
  Modal_NotifyLabel: {
    helpITicketEnglish: "Update me when treatment starts",
    helpITicketHebrew: "עדכן אותי בתחילת הטיפול",
    helpITicketSpanish: "Notificarme al iniciar el tratamiento",
  },

  "modal.criticalLabel": {
    helpITicketEnglish: "Critical \\ Outage",
    helpITicketHebrew: "קריטי \\ תקלה משביתה",
    helpITicketSpanish: "Crítico \\ Interrupción",
  },
  Modal_CriticalLabel: {
    helpITicketEnglish: "Critical \\ Outage",
    helpITicketHebrew: "קריטי \\ תקלה משביתה",
    helpITicketSpanish: "Crítico \\ Interrupción",
  },

  "modal.cancelBtn": {
    helpITicketEnglish: "Cancel",
    helpITicketHebrew: "ביטול",
    helpITicketSpanish: "Cancelar",
  },
  Modal_CancelBtn: {
    helpITicketEnglish: "Cancel",
    helpITicketHebrew: "ביטול",
    helpITicketSpanish: "Cancelar",
  },

  "modal.submittingBtn": {
    helpITicketEnglish: "Submitting...",
    helpITicketHebrew: "שולח...",
    helpITicketSpanish: "Enviando...",
  },
  Modal_SubmittingBtn: {
    helpITicketEnglish: "Submitting...",
    helpITicketHebrew: "שולח...",
    helpITicketSpanish: "Enviando...",
  },

  "modal.submitBtn": {
    helpITicketEnglish: "Submit Ticket",
    helpITicketHebrew: "שלח פנייה",
    helpITicketSpanish: "Enviar ticket",
  },
  Modal_SubmitBtn: {
    helpITicketEnglish: "Submit Ticket",
    helpITicketHebrew: "שלח פנייה",
    helpITicketSpanish: "Enviar ticket",
  },

  "config.title": {
    helpITicketEnglish: "Select SharePoint Ticket List",
    helpITicketHebrew: "בחר רשימת פניות ב-SharePoint",
    helpITicketSpanish: "Seleccionar lista de tickets de SharePoint",
  },
  Config_Title: {
    helpITicketEnglish: "Select SharePoint Ticket List",
    helpITicketHebrew: "בחר רשימת פניות ב-SharePoint",
    helpITicketSpanish: "Seleccionar lista de tickets de SharePoint",
  },

  "config.subtitle": {
    helpITicketEnglish:
      "Please open the property pane and select your SharePoint List to load live service tickets into the dashboard.",
    helpITicketHebrew:
      "אנא פתח את חלונית המאפיינים ובחר את רשימת ה-SharePoint שלך לטעינת פניות.",
    helpITicketSpanish:
      "Abra el panel de propiedades y seleccione su lista de SharePoint.",
  },
  Config_Subtitle: {
    helpITicketEnglish:
      "Please open the property pane and select your SharePoint List to load live service tickets into the dashboard.",
    helpITicketHebrew:
      "אנא פתח את חלונית המאפיינים ובחר את רשימת ה-SharePoint שלך לטעינת פניות.",
    helpITicketSpanish:
      "Abra el panel de propiedades y seleccione su lista de SharePoint.",
  },

  "config.step1Title": {
    helpITicketEnglish: "Step 1: List",
    helpITicketHebrew: "שלב 1: רשימה",
    helpITicketSpanish: "Paso 1: Lista",
  },
  Config_Step1Title: {
    helpITicketEnglish: "Step 1: List",
    helpITicketHebrew: "שלב 1: רשימה",
    helpITicketSpanish: "Paso 1: Lista",
  },

  "config.step1Desc": {
    helpITicketEnglish: "Select target SharePoint ticket list.",
    helpITicketHebrew: "בחר את רשימת פניות היעד.",
    helpITicketSpanish: "Seleccione la lista de tickets de destino.",
  },
  Config_Step1Desc: {
    helpITicketEnglish: "Select target SharePoint ticket list.",
    helpITicketHebrew: "בחר את רשימת פניות היעד.",
    helpITicketSpanish: "Seleccione la lista de tickets de destino.",
  },

  "config.step2Title": {
    helpITicketEnglish: "Step 2: Status",
    helpITicketHebrew: "שלב 2: סטטוס",
    helpITicketSpanish: "Paso 2: Estado",
  },
  Config_Step2Title: {
    helpITicketEnglish: "Step 2: Status",
    helpITicketHebrew: "שלב 2: סטטוס",
    helpITicketSpanish: "Paso 2: Estado",
  },

  "config.step2Desc": {
    helpITicketEnglish: "Map status column & multi-status filter tabs.",
    helpITicketHebrew: "מיפוי עמודת סטטוס ולשוניות סינון.",
    helpITicketSpanish: "Mapear columna de estado y pestañas de filtro.",
  },
  Config_Step2Desc: {
    helpITicketEnglish: "Map status column & multi-status filter tabs.",
    helpITicketHebrew: "מיפוי עמודת סטטוס ולשוניות סינון.",
    helpITicketSpanish: "Mapear columna de estado y pestañas de filtro.",
  },

  "config.step3Title": {
    helpITicketEnglish: "Step 3: Columns",
    helpITicketHebrew: "שלב 3: עמודות",
    helpITicketSpanish: "Paso 3: Columnas",
  },
  Config_Step3Title: {
    helpITicketEnglish: "Step 3: Columns",
    helpITicketHebrew: "שלב 3: עמודות",
    helpITicketSpanish: "Paso 3: Columnas",
  },

  "config.step3Desc": {
    helpITicketEnglish: "Select display columns, order & pagination.",
    helpITicketHebrew: "בחר עמודות לתצוגה, סדר ועימוד.",
    helpITicketSpanish:
      "Seleccione columnas de visualización, orden y paginación.",
  },
  Config_Step3Desc: {
    helpITicketEnglish: "Select display columns, order & pagination.",
    helpITicketHebrew: "בחר עמודות לתצוגה, סדר ועימוד.",
    helpITicketSpanish:
      "Seleccione columnas de visualización, order y paginación.",
  },

  "config.configureBtn": {
    helpITicketEnglish: "Configure Web Part",
    helpITicketHebrew: "הגדר רכיב אינטרנט",
    helpITicketSpanish: "Configurar web part",
  },
  Config_ConfigureBtn: {
    helpITicketEnglish: "Configure Web Part",
    helpITicketHebrew: "הגדר רכיב אינטרנט",
    helpITicketSpanish: "Configurar web part",
  },

  "pagination.showing": {
    helpITicketEnglish: "Showing",
    helpITicketHebrew: "מציג",
    helpITicketSpanish: "Mostrando",
  },
  Pagination_Showing: {
    helpITicketEnglish: "Showing",
    helpITicketHebrew: "מציג",
    helpITicketSpanish: "Mostrando",
  },

  "pagination.to": {
    helpITicketEnglish: "to",
    helpITicketHebrew: "עד",
    helpITicketSpanish: "a",
  },
  Pagination_To: {
    helpITicketEnglish: "to",
    helpITicketHebrew: "עד",
    helpITicketSpanish: "a",
  },

  "pagination.of": {
    helpITicketEnglish: "of",
    helpITicketHebrew: "מתוך",
    helpITicketSpanish: "de",
  },
  Pagination_Of: {
    helpITicketEnglish: "of",
    helpITicketHebrew: "מתוך",
    helpITicketSpanish: "de",
  },

  "pagination.tickets": {
    helpITicketEnglish: "tickets",
    helpITicketHebrew: "פניות",
    helpITicketSpanish: "tickets",
  },
  Pagination_Tickets: {
    helpITicketEnglish: "tickets",
    helpITicketHebrew: "פניות",
    helpITicketSpanish: "tickets",
  },

  "pagination.perPage": {
    helpITicketEnglish: "Per page:",
    helpITicketHebrew: "לדף:",
    helpITicketSpanish: "Por página:",
  },
  Pagination_PerPage: {
    helpITicketEnglish: "Per page:",
    helpITicketHebrew: "לדף:",
    helpITicketSpanish: "Por página:",
  },

  "pagination.firstPage": {
    helpITicketEnglish: "First Page",
    helpITicketHebrew: "דף ראשון",
    helpITicketSpanish: "Primera página",
  },
  Pagination_FirstPage: {
    helpITicketEnglish: "First Page",
    helpITicketHebrew: "דף ראשון",
    helpITicketSpanish: "Primera página",
  },

  "pagination.previousPage": {
    helpITicketEnglish: "Previous Page",
    helpITicketHebrew: "דף קודם",
    helpITicketSpanish: "Página anterior",
  },
  Pagination_PreviousPage: {
    helpITicketEnglish: "Previous Page",
    helpITicketHebrew: "דף קודם",
    helpITicketSpanish: "Página anterior",
  },

  "pagination.nextPage": {
    helpITicketEnglish: "Next Page",
    helpITicketHebrew: "דף הבא",
    helpITicketSpanish: "Página siguiente",
  },
  Pagination_NextPage: {
    helpITicketEnglish: "Next Page",
    helpITicketHebrew: "דף הבא",
    helpITicketSpanish: "Página siguiente",
  },

  "pagination.lastPage": {
    helpITicketEnglish: "Last Page",
    helpITicketHebrew: "דף אחרון",
    helpITicketSpanish: "Última página",
  },
  Pagination_LastPage: {
    helpITicketEnglish: "Last Page",
    helpITicketHebrew: "דף אחרון",
    helpITicketSpanish: "Última página",
  },

  "timeline.statusChanged": {
    helpITicketEnglish: "Status changed: {0} → {1} by {2}",
    helpITicketHebrew: "סטטוס שונה: {0} ← {1} על ידי {2}",
    helpITicketSpanish: "Estado cambiado: {0} → {1} por {2}",
  },
  Timeline_StatusChanged: {
    helpITicketEnglish: "Status changed: {0} → {1} by {2}",
    helpITicketHebrew: "סטטוס שונה: {0} ← {1} על ידי {2}",
    helpITicketSpanish: "Estado cambiado: {0} → {1} por {2}",
  },

  "timeline.ticketCreated": {
    helpITicketEnglish: "Ticket created by {0}",
    helpITicketHebrew: "הפנייה נוצרה על ידי {0}",
    helpITicketSpanish: "Ticket creado por {0}",
  },
  Timeline_TicketCreated: {
    helpITicketEnglish: "Ticket created by {0}",
    helpITicketHebrew: "הפנייה נוצרה על ידי {0}",
    helpITicketSpanish: "Ticket creado por {0}",
  },

  "timeline.tookOwnership": {
    helpITicketEnglish: "{0} took ownership",
    helpITicketHebrew: "{0} לקח/ה בעלות",
    helpITicketSpanish: "{0} tomó la propiedad",
  },
  Timeline_TookOwnership: {
    helpITicketEnglish: "{0} took ownership",
    helpITicketHebrew: "{0} לקח/ה בעלות",
    helpITicketSpanish: "{0} tomó la propiedad",
  },

  "timeline.assigneeChanged": {
    helpITicketEnglish: "Assignee changed to {0} by {1}",
    helpITicketHebrew: "המשויך שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Persona asignada cambiada a {0} por {1}",
  },
  Timeline_AssigneeChanged: {
    helpITicketEnglish: "Assignee changed to {0} by {1}",
    helpITicketHebrew: "המשויך שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Persona asignada cambiada a {0} por {1}",
  },

  "timeline.assigneeUnassigned": {
    helpITicketEnglish: "Assignee unassigned by {0}",
    helpITicketHebrew: "הסרת שיוך על ידי {0}",
    helpITicketSpanish: "Sin asignar por {0}",
  },
  Timeline_AssigneeUnassigned: {
    helpITicketEnglish: "Assignee unassigned by {0}",
    helpITicketHebrew: "הסרת שיוך על ידי {0}",
    helpITicketSpanish: "Sin asignar por {0}",
  },

  "timeline.ticketRejected": {
    helpITicketEnglish: "Ticket closed as Rejected{0} by {1}",
    helpITicketHebrew: "הפנייה נסגרה כנדחתה{0} על ידי {1}",
    helpITicketSpanish: "Ticket cerrado como Rechazado{0} por {1}",
  },
  Timeline_TicketRejected: {
    helpITicketEnglish: "Ticket closed as Rejected{0} by {1}",
    helpITicketHebrew: "הפנייה נסגרה כנדחתה{0} על ידי {1}",
    helpITicketSpanish: "Ticket cerrado como Rechazado{0} por {1}",
  },

  "timeline.autoRouted": {
    helpITicketEnglish: "Auto-routed to team {0}",
    helpITicketHebrew: "נותב אוטומטית לצוות {0}",
    helpITicketSpanish: "Enrutado automáticamente al equipo {0}",
  },
  Timeline_AutoRouted: {
    helpITicketEnglish: "Auto-routed to team {0}",
    helpITicketHebrew: "נותב אוטומטית לצוות {0}",
    helpITicketSpanish: "Enrutado automáticamente al equipo {0}",
  },

  "timeline.teamChanged": {
    helpITicketEnglish: "Assigned team changed to {0} by {1}",
    helpITicketHebrew: "הצוות המשויך שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Equipo asignado cambiado a {0} por {1}",
  },
  Timeline_TeamChanged: {
    helpITicketEnglish: "Assigned team changed to {0} by {1}",
    helpITicketHebrew: "הצוות המשויך שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Equipo asignado cambiado a {0} por {1}",
  },

  "timeline.titleChanged": {
    helpITicketEnglish: "Title changed to \"{0}\" by {1}",
    helpITicketHebrew: "הנושא שונה ל-\"{0}\" על ידי {1}",
    helpITicketSpanish: "Título cambiado a \"{0}\" por {1}",
  },
  Timeline_TitleChanged: {
    helpITicketEnglish: "Title changed to \"{0}\" by {1}",
    helpITicketHebrew: "הנושא שונה ל-\"{0}\" על ידי {1}",
    helpITicketSpanish: "Título cambiado a \"{0}\" por {1}",
  },

  "timeline.descUpdated": {
    helpITicketEnglish: "Description updated by {0}",
    helpITicketHebrew: "התיאור עודכן על ידי {0}",
    helpITicketSpanish: "Descripción actualizada por {0}",
  },
  Timeline_DescUpdated: {
    helpITicketEnglish: "Description updated by {0}",
    helpITicketHebrew: "התיאור עודכן על ידי {0}",
    helpITicketSpanish: "Descripción actualizada por {0}",
  },

  "timeline.faultDescUpdated": {
    helpITicketEnglish: "Fault description updated by {0}",
    helpITicketHebrew: "תיאור התקלה עודכן על ידי {0}",
    helpITicketSpanish: "Descripción del fallo actualizada por {0}",
  },
  Timeline_FaultDescUpdated: {
    helpITicketEnglish: "Fault description updated by {0}",
    helpITicketHebrew: "תיאור התקלה עודכן על ידי {0}",
    helpITicketSpanish: "Descripción del fallo actualizada por {0}",
  },

  "timeline.startDateChanged": {
    helpITicketEnglish: "Start date changed to {0} by {1}",
    helpITicketHebrew: "תאריך התחלה שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Fecha de inicio cambiada a {0} por {1}",
  },
  Timeline_StartDateChanged: {
    helpITicketEnglish: "Start date changed to {0} by {1}",
    helpITicketHebrew: "תאריך התחלה שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Fecha de inicio cambiada a {0} por {1}",
  },

  "timeline.dueDateChanged": {
    helpITicketEnglish: "Due date changed to {0} by {1}",
    helpITicketHebrew: "תאריך יעד שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Fecha de vencimiento cambiada a {0} por {1}",
  },
  Timeline_DueDateChanged: {
    helpITicketEnglish: "Due date changed to {0} by {1}",
    helpITicketHebrew: "תאריך יעד שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Fecha de vencimiento cambiada a {0} por {1}",
  },

  "timeline.criticalChanged": {
    helpITicketEnglish: "Critical flag changed to {0} by {1}",
    helpITicketHebrew: "דגל קריטי שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Estado crítico cambiado a {0} por {1}",
  },
  Timeline_CriticalChanged: {
    helpITicketEnglish: "Critical flag changed to {0} by {1}",
    helpITicketHebrew: "דגל קריטי שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Estado crítico cambiado a {0} por {1}",
  },

  "timeline.notifyChanged": {
    helpITicketEnglish: "Notify requester changed to {0} by {1}",
    helpITicketHebrew: "עדכן מגיש שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Notificar al solicitante cambiado a {0} por {1}",
  },
  Timeline_NotifyChanged: {
    helpITicketEnglish: "Notify requester changed to {0} by {1}",
    helpITicketHebrew: "עדכן מגיש שונה ל-{0} על ידי {1}",
    helpITicketSpanish: "Notificar al solicitante cambiado a {0} por {1}",
  },

  "timeline.attachmentAdded": {
    helpITicketEnglish: "Attachment added ({0}) by {1}",
    helpITicketHebrew: "נוסף קובץ מצורף ({0}) על ידי {1}",
    helpITicketSpanish: "Adjunto añadido ({0}) por {1}",
  },
  Timeline_AttachmentAdded: {
    helpITicketEnglish: "Attachment added ({0}) by {1}",
    helpITicketHebrew: "נוסף קובץ מצורף ({0}) על ידי {1}",
    helpITicketSpanish: "Adjunto añadido ({0}) por {1}",
  },

  "timeline.attachmentRemoved": {
    helpITicketEnglish: "Attachment removed ({0}) by {1}",
    helpITicketHebrew: "הוסר קובץ מצורף ({0}) על ידי {1}",
    helpITicketSpanish: "Adjunto eliminado ({0}) por {1}",
  },
  Timeline_AttachmentRemoved: {
    helpITicketEnglish: "Attachment removed ({0}) by {1}",
    helpITicketHebrew: "הוסר קובץ מצורף ({0}) על ידי {1}",
    helpITicketSpanish: "Adjunto eliminado ({0}) por {1}",
  },

  "timeline.updateEmailSent": {
    helpITicketEnglish: "Update email sent to requester by {0}",
    helpITicketHebrew: "נשלח דוא\"ל עדכון למגיש הפנייה על ידי {0}",
    helpITicketSpanish: "Correo de actualización enviado al solicitante por {0}",
  },
  Timeline_UpdateEmailSent: {
    helpITicketEnglish: "Update email sent to requester by {0}",
    helpITicketHebrew: "נשלח דוא\"ל עדכון למגיש הפנייה על ידי {0}",
    helpITicketSpanish: "Correo de actualización enviado al solicitante por {0}",
  },
};

export const DEFAULT_LIST_TRANSLATION_KEYS_JSON: string = JSON.stringify(
  DEFAULT_LIST_TRANSLATION_KEYS,
  null,
  2,
);
export const DEFAULT_TRANSLATION_KEYS_JSON: string = JSON.stringify(
  DEFAULT_TRANSLATIONS,
  null,
  2,
);
