import { ICalendarList, UserPermissionCheckResult } from "../models/IObjects";
import { PageContext } from "@microsoft/sp-page-context";

export interface IServiceProvider {
  getAllUpcomingEvents(
    lists: string,
    filterEvents: string | undefined
  ): Promise<ICalendarList[]>;
  getSharedMailboxCalendarEvents(
    sharedMailboxUPN: string,
    filterEvents: string
  ): Promise<ICalendarList[]>;
  getCurrentUserCalendarEvents(filterEvents: string): Promise<ICalendarList[]>;
  checkUserPermissions(
    pageContext: PageContext
  ): Promise<UserPermissionCheckResult>;
  getGroupCalendarEvents(
    groupId: string,
    filterEvents: string
  ): Promise<ICalendarList[]>;
  isMember(groupName: string, userID: string): Promise<boolean>;
}
