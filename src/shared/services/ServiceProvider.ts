import { ICalendarList, UserPermissionCheckResult } from "../models/IObjects";
import { IServiceProvider } from "./IServiceProvider";
import { BaseWebPartContext, WebPartContext } from "@microsoft/sp-webpart-base";
import { SPFI } from "@pnp/sp";
import { getSP } from "./pnpjsConfig";
import * as moment from "moment";
import { PageContext } from "@microsoft/sp-page-context";
import "@pnp/graph/groups";
import "@pnp/graph/groups";
import "@pnp/graph/calendars";

export default class SharepointServiceProvider implements IServiceProvider {
  private _sp: SPFI;
  public _webPartContext: BaseWebPartContext;
  public _webAbsoluteUrl: string;

  constructor(_context: WebPartContext) {
    this._webPartContext = _context;
    this._webAbsoluteUrl = _context.pageContext.site.absoluteUrl;
    this._sp = getSP(_context);
  }

  //calendar
  public async getAllUpcomingEvents(
    lists: string,
    filterEvents: string
  ): Promise<ICalendarList[]> {
    const resultItems: ICalendarList[] = [];
    //------------filter out the past events-------------
    const today = new Date();
    const filterStartDate =
      filterEvents === "UpcomingEvents"
        ? today.toISOString()
        : filterEvents === "Previous3months"
        ? moment().subtract(3, "months").toISOString()
        : filterEvents === "Previous6months"
        ? moment().subtract(6, "months").toISOString()
        : filterEvents === "Previous12months"
        ? moment().subtract(1, "year").toISOString()
        : today.toISOString();

    const filterHolidays = `EndDate ge datetime'${filterStartDate}'`;
    //------------filter out the past events-------------

    const allLists = await this._sp.web.lists
      .getById(lists)
      .items.top(4999)
      .filter(`${filterHolidays}`)
      .select("*, FileRef, Workspace")
      .orderBy("EventDate", true)();

    for (let i = 0; i < allLists.length; i++) {
      const item = allLists[i];

      const lst: ICalendarList = {
        Title: item.Title,
        EventDate: item.EventDate,
        EndDate: item.EndDate,
        Category: item.Category,
        Description: item.Description,
        Location: item.Location,
        Id: item.Id,
        fRecurrence: item.fRecurrence,
        status: item.status || "New", // Default to "New" if status is not set
        BannerImage: item.BannerImageUrl !== null ? item.BannerImageUrl : "",
        allDay: item.fAllDayEvent,
      };

      resultItems.push(lst);
    }

    return resultItems;
  }
  public async getSharedMailboxCalendarEvents(
    sharedMailboxUPN: string, // e.g., "teamcalendar@domain.com"
    filterEvents: string
  ): Promise<ICalendarList[]> {
    const client = await this._webPartContext.msGraphClientFactory.getClient(
      "3"
    );

    // Calculate filter dates
    const today = new Date();
    const startDateTime =
      filterEvents === "UpcomingEvents"
        ? today.toISOString()
        : filterEvents === "Previous3months"
        ? moment().subtract(3, "months").toISOString()
        : filterEvents === "Previous6months"
        ? moment().subtract(6, "months").toISOString()
        : filterEvents === "Previous12months"
        ? moment().subtract(1, "year").toISOString()
        : today.toISOString();

    // Call Microsoft Graph API for the shared mailbox calendar
    const response = await client
      .api(`/users/${sharedMailboxUPN}/calendar/events`)
      .filter(`end/dateTime ge '${startDateTime}'`)
      .orderby("start/dateTime")
      .top(500)
      .get();

    // Map Graph events → your ICalendarList model
    const items: ICalendarList[] = response.value.map((event: any) => ({
      Title: event.subject,
      EventDate: event.start?.dateTime,
      EndDate: event.end?.dateTime,
      Category: event.categories?.[0] || "",
      Description: event.bodyPreview,
      Location: event.location?.displayName || "",
      Id: event.id,
      fRecurrence: event.recurrence ? true : false,
      status: event.showAs || "new",
      BannerImage: "", // Graph doesn’t store this
      allDay: event.isAllDay,
    }));
    //  console.log(items);

    return items;
  }
  // const client = await this._webPartContext.msGraphClientFactory.getClient("3");
  // const response = await client
  //   .api(`/groups/${groupId}/calendar/events`)
  //   .orderby("start/dateTime")
  //   .top(50)
  //   .get();

  public async getGroupCalendarEvents(
    groupId: string,
    filterEvents: string
  ): Promise<ICalendarList[]> {
    try {
      const today = new Date();

      // Calculate filter startDateTime
      const startDateTime =
        filterEvents === "UpcomingEvents"
          ? today.toISOString()
          : filterEvents === "Previous3months"
          ? moment().subtract(3, "months").toISOString()
          : filterEvents === "Previous6months"
          ? moment().subtract(6, "months").toISOString()
          : filterEvents === "Previous12months"
          ? moment().subtract(1, "year").toISOString()
          : today.toISOString();

      // Use Microsoft Graph directly
      const client = await this._webPartContext.msGraphClientFactory.getClient(
        "3"
      );
      const response = await client
        .api(`/groups/${groupId}/events`)
        .filter(`end/dateTime ge '${startDateTime}'`)
        .orderby("start/dateTime asc")
        .top(5000)
        .get();

      return response.value.map((event: any) => ({
        Title: event.subject,
        EventDate: event.start?.dateTime,
        EndDate: event.end?.dateTime,
        Category: event.categories?.[0] || "",
        Description: event.bodyPreview,
        Location: event.location?.displayName || "",
        Id: event.id,
        fRecurrence: !!event.recurrence,
        status: event.showAs || "new",
        BannerImage: "",
        allDay: event.isAllDay,
      }));
    } catch (error) {
      console.error("Error fetching group calendar events:", error);
      return [];
    }
  }

  public async getCurrentUserCalendarEvents(
    filterEvents: string
  ): Promise<ICalendarList[]> {
    const client = await this._webPartContext.msGraphClientFactory.getClient(
      "3"
    );

    // Define time filter
    const today = new Date();
    const startDateTime =
      filterEvents === "UpcomingEvents"
        ? today.toISOString()
        : filterEvents === "Previous3months"
        ? moment().subtract(3, "months").toISOString()
        : filterEvents === "Previous6months"
        ? moment().subtract(6, "months").toISOString()
        : filterEvents === "Previous12months"
        ? moment().subtract(1, "year").toISOString()
        : today.toISOString();

    const response = await client
      .api(`/me/calendar/events`)
      .filter(`end/dateTime ge '${startDateTime}'`)
      .orderby("start/dateTime")
      .top(500)
      .get();
    // console.log(response);
    return response.value.map((event: any) => ({
      Title: event.subject,
      EventDate: event.start?.dateTime,
      EndDate: event.end?.dateTime,
      Category: event.categories?.[0] || "",
      Description: event.bodyPreview,
      Location: event.location?.displayName || "",
      Id: event.id,
      fRecurrence: !!event.recurrence,
      BannerImage: "",
      allDay: event.isAllDay,
    }));
  }
  public async isMember(groupID: string, userMail: string): Promise<boolean> {
    try {
      // Extract the actual groupId
      const groupId = groupID.split("|")[2];

      // Get users of the current group by Id
      const graphClient: any =
        await this._webPartContext.msGraphClientFactory.getClient("3");
      const members = await graphClient
        .api(`/groups/${groupId}/members`)
        .version("v1.0")
        .get();

      const users = members.value || [];
      const filteredMembers = users.filter(
        (member: { mail: string }) => member.mail === userMail
      );

      return filteredMembers.length > 0;
    } catch (error) {
      console.error("Error checking group membership:", error);
      if (error.code === "Authorization_RequestDenied") {
        const confirmMessage =
          "Please grant Group.Read.All API permissions to view the web part. Click OK to follow the steps";
        if (window.confirm(confirmMessage)) {
          window.open(
            "https://www.sharepointdesigns.com/blog/how-to-grant-api-permissions-in-sharepoint-admin",
            "_blank"
          );
        }
      }

      return false; // Default to false in case of an error
    }
  }
  public checkUserPermissions = async (
    pageContext: PageContext
  ): Promise<UserPermissionCheckResult> => {
    const sp = getSP();
    const currentUserEmail = pageContext?.user?.email?.toLowerCase();
    const isSiteAdmin = pageContext?.legacyPageContext?.isSiteAdmin ?? false;
    const isSiteOwner = pageContext?.legacyPageContext?.isSiteOwner ?? false;

    const ownerGroupUsers = await sp.web.associatedOwnerGroup.users();
    const memberGroupUsers = await sp.web.associatedMemberGroup.users();

    const isInOwnerGroup = ownerGroupUsers.some(
      (user: { Email: string }) =>
        user.Email?.toLowerCase() === currentUserEmail
    );

    const isInMemberGroup = memberGroupUsers.some(
      (user: { Email: string }) =>
        user.Email?.toLowerCase() === currentUserEmail
    );

    return {
      isInOwnerGroup,
      isInMemberGroup,
      isSiteAdmin,
      isSiteOwner,
      canEdit: isInOwnerGroup || isInMemberGroup || isSiteAdmin || isSiteOwner,
    };
  };

  /**
   *
   */
}
