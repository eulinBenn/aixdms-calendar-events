import React from "react";
import { useState, useEffect, useCallback } from "react";
import UpcomingEvents from "./controls/UpcomingEvents/UpcomingEvents";
import "../../../../index.css";
import CalendarControl from "./controls/Calendar/CalendarView";
import {
  DatePicker,
  defaultDatePickerStrings,
} from "@fluentui/react/lib/DatePicker";
import { IconButton } from "@fluentui/react/lib/Button";
import { Link } from "@fluentui/react/lib/Link";
import styles from "../Calendar.module.scss";
import { ICalendarList } from "../../../../shared/models/IObjects";
import { ICalendarProps } from "../ICalendarProps";
import { isUserAvailable } from "../../../../shared/utils/helper";

const CalendarUpcomingEvents: React.FC<ICalendarProps> = (
  props
) => {
  const [getDayDetails, setGetDayDetails] = useState<string>("");
  const [events, setEvents] = useState<ICalendarList[]>([]);
  const [selectedDate, setSelectedDate] = useState<Date | undefined>(undefined);
  const [fetchStatus, setFetchStatus] = useState<string>(
    "Loading Please Wait......"
  );
  const [userCanEdit, setCanUserEdit] = useState<boolean>(false);
  const [isFilterCleared, setIsFilterCleared] = useState<boolean>(false);

  // Fetch data on component mount
  const { context } = props;

  //check user permissions
  const checkUserGroupMembership = useCallback(async (): Promise<void> => {
    try {
      const result = await props.provider.checkUserPermissions(
        context.pageContext
      );

      setCanUserEdit(result.canEdit);
    } catch (err) {
      console.error("Error checking user group membership:", err);
    }
  }, [context.pageContext]);

  // Fetch events by source type
  const fetchEventsBySource = async (): Promise<ICalendarList[]> => {
    const { eventSource, filterEvents = "UpcomingEvents" } =
      props.attributes.config;

    try {
      switch (eventSource) {
        case "list":
          if (!props.attributes.listID) return [];
          return await props.provider.getAllUpcomingEvents(
            props.attributes.listID,
            filterEvents
          );

        case "sharedMailbox":
          if (!props.attributes.config.sharedMailbox) return [];
          return await props.provider.getSharedMailboxCalendarEvents(
            props.attributes.config.sharedMailbox,
            filterEvents
          );

        case "currentUser":
          return await props.provider.getCurrentUserCalendarEvents(
            filterEvents
          );

        case "groupMailbox":
          if (!props.attributes.config.groupId) return [];
          return await props.provider.getGroupCalendarEvents(
            props.attributes.config.groupId,
            filterEvents
          );

        default:
          // Default to list if no eventSource is specified
          if (!props.attributes.listID) return [];
          return await props.provider.getAllUpcomingEvents(
            props.attributes.listID,
            filterEvents
          );
      }
    } catch (error: any) {
      console.error("Error fetching events:", error);
      throw error;
    }
  };

  const loadEvents = async (): Promise<void> => {
    try {
      const fetchedEvents = await fetchEventsBySource();
      setEvents(fetchedEvents);

      // Set different status messages based on eventSource
      if (fetchedEvents.length > 0) {
        setFetchStatus("");
      } else {
        const { eventSource } = props.attributes.config;
        let noEventsMessage = "";

        switch (eventSource) {
          case "list":
            noEventsMessage = "No events found in the selected SharePoint list";
            break;
          case "sharedMailbox":
            noEventsMessage = "No events found in the shared mailbox calendar";
            break;
          case "currentUser":
            noEventsMessage = "No events found in your personal calendar";
            break;
          case "groupMailbox":
            noEventsMessage = "No events found in the group calendar";
            break;
          default:
            noEventsMessage = "Sorry No Events Found";
        }

        setFetchStatus(noEventsMessage);
      }
    } catch (error: any) {
      const { eventSource } = props.attributes.config;
      let errorMessage = "";

      switch (eventSource) {
        case "list":
          errorMessage = `Error loading events from SharePoint list: ${
            error?.message ?? "Unknown error"
          }`;
          break;
        case "sharedMailbox":
          errorMessage = `Error loading events from shared mailbox: ${
            error?.message ?? "Unknown error"
          }`;
          break;
        case "currentUser":
          errorMessage = `Error loading your personal calendar: ${
            error?.message ?? "Unknown error"
          }`;
          break;
        case "groupMailbox":
          errorMessage = `Error loading group calendar events: ${
            error?.message ?? "Unknown error"
          }`;
          break;
        default:
          errorMessage = error?.message ?? "Error fetching events";
      }

      setFetchStatus(errorMessage);
      setEvents([]);
    }
  };

  // Fetch events on prop changes
  useEffect(() => {
    loadEvents().catch(console.error);
    checkUserGroupMembership().catch(console.error);

    // Remove elements from DOM
    const list = document.getElementsByClassName("webPartContainer");
    Array.from(list).forEach(
      (element: HTMLDivElement) => (element.style.display = "none")
    );

    const commentSection = document.getElementById("CommentsWrapper");
    if (commentSection) commentSection.style.display = "none";
  }, [
    props.attributes.listID,
    props.attributes.config.filterEvents,
    props.attributes.config.eventSource,
    props.attributes.config.sharedMailbox,
    props.attributes.config.groupId,
  ]);

  // Helper function to check if a user is in a group

  const handleCallBack = useCallback((CalendarData: string): void => {
    setGetDayDetails(CalendarData);
  }, []);

  const showAll = (): void => {
    setGetDayDetails("");
    setSelectedDate(undefined);
    setIsFilterCleared(!isFilterCleared);
  };

  // const eventssArray = events.map((item) =>
  //   moment(item.EventDate).format("DD, MMMM, YYYY")
  // );

  const userPermission = (props.context?.pageContext?.legacyPageContext
    ?.isSiteAdmin ||
    props.context?.pageContext?.legacyPageContext?.isSiteOwner ||
    userCanEdit) && (
    <>
      <span
        className={`add_events`}
        style={{
          marginTop: `${
            props.attributes.config.viewType === "Layout3" ? "5px" : "0px"
          }`,
        }}
        onClick={() => {
          window.open(
            `${props.attributes.config.url}/_layouts/15/Event.aspx?ListGuid=${props.attributes.listID}&Mode=Edit`
          );
        }}
      >
        + Add Event
      </span>
    </>
  );

  const toggle =
    getDayDetails || selectedDate ? styles.showButton : styles.Clear;
  const headingStyles: { [key: string]: React.CSSProperties } = {
    h1: { fontSize: "2.5em", fontWeight: "bold" },
    h2: { fontSize: "2em", fontWeight: "bold" },
    h3: { fontSize: "1.75em", fontWeight: "bold" },
    h4: { fontSize: "1.5em", fontWeight: "bold" },
    p: { fontSize: "22px", fontWeight: "normal" },
  };
  const selectedStyle =
    headingStyles[props.attributes.webPartHeader.headingLevel || "p"];
  // Removed unused renderLayout function

  return (
    <div
      className={`${styles.DIY2mainContainer} DIY2mainContainer `}
      style={{
        backgroundColor:
          props.attributes.config.viewType === "Horizontal" ||
          props.attributes.config.viewType === "Layout3"
            ? "white"
            : "transparent",
        borderTop:
          props.attributes.config.viewType === "Horizontal"
            ? "2px solid"
            : "0px",
      }}
    >
      <>
        <div
          className={`${styles.card_header}`}
          style={{
            ...selectedStyle,
            padding:
              props.attributes.config.viewType === "Horizontal"
                ? "10px 15px 3px 15px"
                : "10px 15px 3px 0px",
          }}
        >
          {!props.attributes.webPartHeader.hidden ? (
            <div className={styles.contentHeader}>
              <div className={styles.contentBox__heading}>
                {props.attributes.webPartHeader.headingLevel === "h4" ? (
                  <h4 className={styles.WebPartTitle}>
                    {props.attributes.webPartHeader.title}
                  </h4>
                ) : props.attributes.webPartHeader.headingLevel === "h3" ? (
                  <h3 className={styles.WebPartTitle}>
                    {props.attributes.webPartHeader.title}
                  </h3>
                ) : props.attributes.webPartHeader.headingLevel === "h2" ? (
                  <h2 className={styles.WebPartTitle}>
                    {props.attributes.webPartHeader.title}
                  </h2>
                ) : props.attributes.webPartHeader.headingLevel === "h1" ? (
                  <h1 className={styles.WebPartTitle}>
                    {props.attributes.webPartHeader.title}
                  </h1>
                ) : props.attributes.webPartHeader.headingLevel === "normal" ? (
                  <p className={styles.WebPartTitle}>
                    {props.attributes.webPartHeader.title}
                  </p>
                ) : null}
              </div>
              <div className={styles.morelinkitems}>
                <button onClick={showAll} className={`${toggle}`}>
                  X
                </button>
                {!props.attributes.config.viewAll && (
                  <div className={styles.datePicker}>
                    <DatePicker
                      allowTextInput
                      ariaLabel="Select a date"
                      value={selectedDate}
                      onSelectDate={(date: Date) => setSelectedDate(date)}
                      // DatePicker uses English strings by default. For localized apps, you must override this prop.
                      strings={defaultDatePickerStrings}
                    />
                  </div>
                )}

                {props.attributes.webPartHeader.showSeeAll && (
                  <div className={styles.viewAllContainer}>
                    <div
                      className={styles.viewAll}
                      onClick={() => {
                        window.open(
                          props.attributes.config.viewAllUrl
                            ? props.attributes.config.viewAllUrl
                                ?.replace(
                                  "{siteUrl}",
                                  props.attributes.config.url
                                )
                                ?.replace("{listID}", props.attributes.listID)
                            : "#",
                          props.attributes.config.viewAllUrl
                            ? "_blank"
                            : undefined
                        );
                      }}
                      data-interception="off"
                    >
                      View all
                    </div>
                  </div>
                )}
                {props.attributes.webPartHeader.showAdmin &&
                props.attributes.webPartHeader.webPartAdmin !== undefined &&
                isUserAvailable(
                  props.context.pageContext.user.email,
                  props.attributes.webPartHeader.webPartAdmin
                ) ? (
                  <Link
                    href={`${props.context.pageContext.web.serverRelativeUrl}/Lists/Events/calendar.aspx`}
                  >
                    <IconButton
                      iconProps={{ iconName: "Settings" }}
                      title="Admin"
                      ariaLabel="Admin"
                    />
                  </Link>
                ) : (
                  ""
                )}
              </div>
            </div>
          ) : (
            ""
          )}
        </div>
        <div
          className={styles.componentsContainer}
          style={{
            flexDirection:
              props.attributes.config.viewType === "Horizontal" ||
              props.attributes.config.viewType === "Layout3"
                ? "row"
                : "column",
            backgroundColor:
              props.attributes.config.viewType === "Layout4"
                ? "transparent"
                : props.attributes.config.color,
            margin:
              props.attributes.config.viewType === "Layout3" ? "40px" : "0px",
            borderRadius:
              props.attributes.config.viewType === "Horizontal" ||
              props.attributes.config.viewType === "Layout3"
                ? "0px"
                : "15px",
          }}
        >
          {props.attributes.config.viewType === "Horizontal" ||
          props.attributes.config.viewType === "Vertical" ? (
            <>
              {props.attributes.config.viewAll && (
                <div className={styles.componentWrapper}>
                  <CalendarControl
                    events={events}
                    parentCallBack={handleCallBack}
                    lists={props.attributes.listID}
                    provider={props.provider}
                    viewAll={props.attributes.config.viewAll}
                    isCleared={isFilterCleared}
                    borderRadius={props.attributes.config.borderRadius}
                    colorText={props.attributes.config.colorText}
                    viewType={props.attributes.config.viewType}
                  />
                </div>
              )}
              <div className={styles.componentWrapper}>
                <UpcomingEvents
                  fetchStatus={fetchStatus}
                  events={events}
                  eventSource={props.attributes.config.eventSource ?? ""}
                  parentCallBack={handleCallBack}
                  filterSelectedDate={getDayDetails}
                  selectedDate={selectedDate}
                  context={props.context}
                  displayMode={props.displayMode}
                  url={props.attributes.config.url}
                  lists={props.attributes.listID}
                  filePickerContext={props.attributes.config.filePickerContext}
                  provider={props.provider}
                  viewAll={props.attributes.config.viewAll}
                  addEventJSX={userPermission}
                  viewType={props.attributes.config.viewType}
                  showIcons={props.attributes.config.ShowIcons}
                />
              </div>
            </>
          ) : null}
        </div>
      </>
    </div>
  );
};

export default CalendarUpcomingEvents;
