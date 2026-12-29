/** Default operational SharePoint list titles used when configuration supplies no override. */
export const IITicketListNames = {
  Tickets: 'iTicket Tickets',
  Comments: 'HelpDeskComments',
  InternalComments: 'Internal IT Comments'
} as const;

export type IITicketListNameKey = keyof typeof IITicketListNames;

