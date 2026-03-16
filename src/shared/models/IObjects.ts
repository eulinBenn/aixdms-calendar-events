//calendar
export interface ICalendarList {
  Title: string;
  EventDate: string;
  EndDate: string;
  Category: string;
  Description: string;
  Location: string;
  Id: number;
  allDay: boolean;
  BannerImage: string;
  fRecurrence: boolean;
  status: string;
}
export interface UserPermissionCheckResult {
  isInOwnerGroup: boolean;
  isInMemberGroup: boolean;
  isSiteAdmin: boolean;
  isSiteOwner: boolean;
  canEdit: boolean;
}
export interface IDragabbleElement {
  id: string;
  element: React.ReactElement;
}
