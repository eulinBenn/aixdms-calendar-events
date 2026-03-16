import React from "react";
import styles from "./UpcomingEvents.module.scss";
import moment from "moment-timezone";
import AddToCalendar from "@culturehq/add-to-calendar";
import "./UpcomingEvent.css";
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import { BaseWebPartContext, WebPartContext } from "@microsoft/sp-webpart-base";
import { Icon } from "@fluentui/react/lib/Icon";

import { DisplayMode } from "@microsoft/sp-core-library";
import { ICalendarList } from "../../../../../../shared/models/IObjects";
import { IServiceProvider } from "../../../../../../shared/services/IServiceProvider";
import { generateICSContent } from "../../../../../../shared/utils/helper";

export interface IUpcomingEventsProps {
  fetchStatus: string;
  events: ICalendarList[];
  lists: string;
  provider: IServiceProvider;
  url: string;
  displayMode: DisplayMode;
  context: WebPartContext;
  filterSelectedDate?: string;
  filePickerContext: BaseWebPartContext;
  selectedDate?: Date | undefined;
  parentCallBack?: (date: string) => void;
  numberOfEvents?: number;
  viewAll?: boolean;
  addEventJSX: React.ReactNode;
  viewType: string;
  showIcons: boolean;
  eventSource: string;
}
export interface IUpcomingEventsState {
  listItemValue: ICalendarList[];
}
export default class UpcomingEvents extends React.Component<
  IUpcomingEventsProps,
  IUpcomingEventsState
> {
  constructor(props: IUpcomingEventsProps) {
    super(props);
    this.state = {
      listItemValue: [],
    };
  }
  public async componentDidMount(): Promise<void> {
    this.setState({ listItemValue: this.props.events });
    // this.props.provider.getAllUpcomingEvents(this.props.lists).then((items) => {
    //   this.setState({ listItemValue: items });
    // });
  }
  public componentDidUpdate(prevProps: IUpcomingEventsProps): void {
    if (prevProps !== this.props) {
      this.setState({ listItemValue: this.props.events });
    }
  }
  public handleGenerateICS(item: ICalendarList): string {
    // Example event details
    const eventDetails = {
      title: item.Title || "Untitled Event",
      startDate: item.EventDate, // YYYY-MM-DDTHH:mm:ss
      endDate: item.EndDate, // YYYY-MM-DDTHH:mm:ss
      description: item.Description || "",
      location: item.Location || "",
    };

    // Generate ICS content
    const icsContent = generateICSContent(eventDetails);

    // Create a Blob for the ICS content
    const blob = new Blob([icsContent], {
      type: "text/calendar;charset=utf-8",
    });
    return URL.createObjectURL(blob);
  }

  public render(): React.ReactElement<IUpcomingEventsProps> {
    const newItems = this.state.listItemValue.filter((selecteddate) => {
      if (this.props.filterSelectedDate === "") {
        // If no date filter is selected, include items that have not ended yet
        return (
          moment().toISOString() <= moment(selecteddate.EndDate).toISOString()
        );
      }
      const clickedDate = moment
        .utc(this.props.filterSelectedDate)
        .format("MM-DD-YYYY");
      const sdate = moment.utc(selecteddate.EventDate).format("MM-DD-YYYY");
      const edate = moment.utc(selecteddate.EndDate).format("MM-DD-YYYY");
      return clickedDate >= sdate && clickedDate <= edate;
    });
    // .sort((a, b) => a.EventDate - b.EventDate);
    const allEvents = this.state.listItemValue.filter((selecteddate) => {
      if (
        this.props.selectedDate === undefined ||
        this.props.selectedDate === null
      ) {
        return (
          moment().toISOString() <= moment(selecteddate.EndDate).toISOString()
        );
      } else if (this.props.selectedDate) {
        const clickedDate = moment(this.props.selectedDate).format(
          "MM-DD-YYYY"
        );
        const sdate = moment.utc(selecteddate.EventDate).format("MM-DD-YYYY");
        const edate = moment.utc(selecteddate.EndDate).format("MM-DD-YYYY");
        return clickedDate >= sdate && clickedDate <= edate;
      }
    });
    // .sort((a, b) => a.EventDate - b.EventDate);

    //Events list
    const EventUrl = this.props.url + "/_layouts/15/Event.aspx?ListGuid=";
    if (!this.props.lists) {
      return (
        <Placeholder
          iconName="EventDate"
          iconText="Calendar"
          description="Please select an event list to view the events."
          buttonLabel="Configure"
          hideButton={this.props.displayMode === DisplayMode.Read}
          onConfigure={this.props.filePickerContext.propertyPane.open}
        />
      );
    }

    return (
      <div className={`${styles.diy2_upcoming_events_col}`}>
        <div className="">
          <div className={styles.subHeaaderContainer}>
            <div
              className={styles.events_heading}
              style={{ marginTop: "10px" }}>
              UPCOMING EVENTS
            </div>
            {this.props.eventSource === "list" && this.props.addEventJSX}
          </div>
          <div className={`${styles.events_list} ${styles.event_ver_scroll}`}>
            {this.props.viewAll ? (
              newItems.length > 0 ? (
                newItems.slice(0, this.props.viewAll ? 3 : 1000).map((item) => {
                  const icon =
                    item.Category === "Meeting" ? (
                      <Icon
                        iconName="ManagerSelfService"
                        style={{
                          fontSize: "32px",
                        }}
                      />
                    ) : item.Category === "Work hours" ? (
                      <Icon
                        iconName="Work"
                        style={{
                          fontSize: "32px",
                        }}
                      />
                    ) : item.Category === "Business" ? (
                      <Icon
                        iconName="BusinessCenterLogo"
                        style={{
                          fontSize: "32px",
                        }}
                      />
                    ) : item.Category === "Get-together" ? (
                      <Icon
                        iconName="Group"
                        style={{
                          fontSize: "32px",
                        }}
                      />
                    ) : item.Category === "Gifts" ? (
                      <Icon
                        iconName="Giftbox"
                        style={{
                          fontSize: "32px",
                        }}
                      />
                    ) : item.Category === "Anniversary" ? (
                      <Icon
                        iconName="Balloons"
                        style={{
                          fontSize: "32px",
                        }}
                      />
                    ) : item.Category === "Birthday" ? (
                      <Icon
                        iconName="BirthdayCake"
                        style={{
                          fontSize: "32px",
                        }}
                      />
                    ) : item.Category === "Holiday" ? (
                      <Icon
                        iconName="ZeroDayCalendar"
                        style={{
                          fontSize: "32px",
                        }}
                      />
                    ) : (
                      <Icon
                        iconName="Calendar"
                        style={{
                          fontSize: "32px",
                        }}
                      />
                    );
                  return (
                    <>
                      <div
                        className={styles.events}
                        style={{
                          borderBottom:
                            this.props.viewType === "Horizontal"
                              ? "1px solid #edf0f2"
                              : "0px solid",
                        }}>
                        <div className={styles.iconTitle}>
                          {this.props.showIcons && (
                            <div className={styles.event_pic}>{icon}</div>
                          )}
                          <div className={styles.event_title_date}>
                            <a
                              href={
                                EventUrl +
                                this.props.lists +
                                "&ItemId=" +
                                item.Id
                              }
                              rel="noreferrer"
                              target="_blank"
                              data-interception="off"
                              title={item.Title}>
                              {item.Title}
                            </a>

                            <p
                              className={`text-muted ${styles.event_timing_font}`}>
                              {item.allDay === true
                                ? "All Day"
                                : moment(item.EventDate).format("h:mm A") +
                                  " - " +
                                  moment(item.EndDate).format("h:mm A")}
                              ,{" "}
                              {moment
                                .utc(item.EventDate)
                                .isSame(moment.utc(item.EndDate), "day")
                                ? moment.utc(item.EventDate).format("DD MMM")
                                : moment.utc(item.EventDate).format("DD MMM") +
                                  " - " +
                                  moment.utc(item.EndDate).format("DD MMM")}
                            </p>
                          </div>
                        </div>

                        <div className={styles.add_TOoutlook}>
                          {/* https://outlook.live.com/owa/?rru=addevent&startdt=20160917T001500Z&enddt=20160917T014500Z&subject=Sample%20Event&location=Portland%2C%20OR&body=This%20is%20the%20sample%20event%20provided%20as%20an%20example%20only&allday=false&uid=1635318061863_600629732081&path=/calendar/view/Month */}
                          <button type="button" className="">
                            <div style={{ display: "none" }}>
                              <AddToCalendar
                                event={{
                                  name: `${item.Title}`,
                                  details: `${item.Description}`,
                                  location: `${item.Location}`,
                                  startsAt: `${item.EventDate}`,
                                  endsAt: `${item.EndDate}`,
                                }}
                              />
                            </div>
                            <a
                              download={`${item.Title.replace(/ /g, "_")}.ics`}
                              href={this.handleGenerateICS(item)}
                              title={item.Title}>
                              <Icon iconName="Add" className={styles.icon} />
                              &nbsp;Add to Outlook
                            </a>
                          </button>
                        </div>
                      </div>
                    </>
                  );
                })
              ) : (
                <div className={styles.noEventsFound}>
                  {this.props.fetchStatus
                    ? this.props.fetchStatus
                    : "Sorry No Events Found"}
                </div>
              )
            ) : allEvents.length > 0 ? (
              <div className={`${styles.AllEvents}`}>
                {allEvents.map((item, key) => {
                  return (
                    <div
                      key={key}
                      className={`${styles.events} ${styles.allEventItem}`}
                      style={{ display: "block" }}>
                      <div className={styles.event_title_date_addcalendar}>
                        <a
                          href={
                            EventUrl + this.props.lists + "&ItemId=" + item.Id
                          }
                          rel="noreferrer"
                          target="_blank"
                          data-interception="off"
                          className={styles.eventTitle}>
                          {item.Title}
                        </a>
                        <p>
                          {moment.utc(item.EventDate).format("MMMM D  |  ")}
                          {item.allDay === true
                            ? "All Day"
                            : moment.utc(item.EventDate).format("LT") +
                              " " +
                              moment.utc(item.EndDate).format("LT")}
                        </p>
                      </div>
                      <div className={styles.add_TOoutlook}>
                        <button
                          type="button"
                          className=""
                          style={{ padding: "8px" }}>
                          <div style={{ display: "none" }}>
                            <AddToCalendar
                              event={{
                                name: `${item.Title}`,
                                details: `${item.Description}`,
                                location: `${item.Location}`,
                                startsAt: `${item.EventDate}`,
                                endsAt: `${item.EndDate}`,
                              }}
                            />
                          </div>
                          <a
                            download={`${item.Title.replace(/ /g, "_")}.ics`}
                            href={this.handleGenerateICS(item)}
                            title={item.Title}>
                            <i
                              className={`ms-Icon ms-Icon--Add ${styles.icon}`}
                              aria-hidden="true"
                            />{" "}
                            Add to Outlook
                          </a>
                        </button>
                      </div>
                    </div>
                  );
                })}
              </div>
            ) : (
              <div className={styles.noEventsFound}>
                {this.props.fetchStatus
                  ? this.props.fetchStatus
                  : "Sorry No Events Found"}
              </div>
            )}
          </div>
        </div>
      </div>
    );
  }
}
