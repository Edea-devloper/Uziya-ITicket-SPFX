/** Stored comment model used when saving public or internal ticket discussions. */
export interface ITicketComment {
  id?: number;
  title?: string;
  ticketId: number;
  comment: string;
  commentedBy: string;
  commentedDate: string;
  isInternal?: boolean;
  active?: boolean;
}
