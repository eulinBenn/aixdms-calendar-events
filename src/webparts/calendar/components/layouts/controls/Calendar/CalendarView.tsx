import * as React from "react";
import { useState, useEffect } from "react";
import Calendar from "react-calendar";
import "react-calendar/dist/Calendar.css";
import "./Calendar.css";
import * as moment from "moment";
import { ICalendarList } from "../../../../../../shared/models/IObjects";
import { IServiceProvider } from "../../../../../../shared/services/IServiceProvider";

export interface ICalendarProps {
  events: ICalendarList[];
  lists?: string;
  provider: IServiceProvider;
  parentCallBack?: (date: string) => void;
  viewAll?: boolean;
  isCleared?: boolean;
  borderRadius: number | undefined;
  colorText: string;
  viewType: string;
}

const CalendarControl: React.FC<ICalendarProps> = ({
  events,
  parentCallBack,
  isCleared,
  borderRadius,
  colorText,
  viewType,
}) => {
  const [highlightDates, setHighlightDates] = useState<ICalendarList[]>([]);
  const [highlightSelectedDate, setHighlightSelectedDate] =
    useState<string>("");
  const changeWeekName = (): void => {
    const days = document.getElementsByClassName(
      "react-calendar__month-view__weekdays__weekday"
    );
    for (let i = 0; i < days.length; i++) {
      const d = days[i];
      const abbr = d.getElementsByTagName("abbr")[0];
      if (abbr) {
        abbr.innerHTML = abbr.innerHTML.substring(0, 1);
      }
    }
  };
  useEffect(() => {
    setHighlightDates(events);
    handleViewChange();
    changeWeekName();
  }, [events]);

  useEffect(() => {
    const hightlightSDate = (): void => {
      const abbrElements = document.querySelectorAll(
        ".react-calendar__tile abbr"
      );
      abbrElements.forEach((abbrElement) => {
        const ariaLabel = abbrElement.getAttribute("aria-label");
        if (highlightSelectedDate === moment(ariaLabel).format("YYYY-MM-DD")) {
          return abbrElement.classList.add("selected");
        } else {
          return abbrElement.classList.remove("selected");
        }
      });
    };
    hightlightSDate();
  }, [highlightSelectedDate]);

  useEffect(() => {
    setHighlightSelectedDate("");
  }, [isCleared]);

  const dateHighlight = highlightDates.flatMap((date) => {
    const startDate = moment.utc(date.EventDate);
    const endDate = moment.utc(date.EndDate);
    const duration = moment.duration(endDate.diff(startDate)).asDays();

    if (duration > 0) {
      const dates = [];
      for (let i = 0; i <= duration; i++) {
        dates.push(startDate.clone().add(i, "days").format("YYYY-MM-DD"));
      }
      return dates;
    } else {
      return startDate.format("YYYY-MM-DD");
    }
  });
  useEffect(() => {
    if (borderRadius && colorText && viewType) {
      document.body.style.setProperty(
        "--calendar-border-radius",
        `${borderRadius}px`
      );
      document.body.style.setProperty("--calendar-text-color", `${colorText}`);
      const marginStyle = viewType === "Horizontal" ? "0 0 10px 0" : "10px";
      const borderBottomStyle =
        viewType === "Horizontal" ? "0px solid" : "2px solid #ebebeb";
      const bgColorStyle =
        viewType === "Horizontal" ? "#d5d5d569" : "transparent";
      document.body.style.setProperty("--calendar-margin", `${marginStyle}`);
      document.body.style.setProperty(
        "--calendar-border-bottom",
        borderBottomStyle
      );
      document.body.style.setProperty(
        "--calendar-background-color",
        bgColorStyle
      );
    }
  }, [borderRadius, colorText, viewType]);
  const handleDayClick = (clickedDate: Date): void => {
    setHighlightSelectedDate(moment(clickedDate).format("YYYY-MM-DD"));
    if (parentCallBack) {
      parentCallBack(moment(clickedDate).format("MM-DD-YYYY"));
    }
  };
  function highlightSDate(): void {
    const abbrElements = document.querySelectorAll(
      ".react-calendar__tile abbr"
    );
    abbrElements.forEach((abbrElement) => {
      const ariaLabel = abbrElement.getAttribute("aria-label");
      if (highlightSelectedDate === moment(ariaLabel).format("YYYY-MM-DD")) {
        abbrElement.classList.add("selected");
      } else {
        abbrElement.classList.remove("selected");
      }
    });
  }

  function handleViewChange(): void {
    setTimeout(() => {
      // Select all abbr elements inside the calendar tiles
      const abbrElements = document.querySelectorAll(
        ".react-calendar__tile abbr"
      );

      abbrElements.forEach((abbrElement) => {
        // Check if the abbr element's text is a single digit
        if (
          abbrElement &&
          abbrElement.textContent &&
          abbrElement.textContent.trim().length === 1
        ) {
          // Prepend a "0" to single-digit dates
          abbrElement.textContent = "0" + abbrElement.textContent.trim();
        }
      });

      // Highlight the selected date
      highlightSDate();
    }, 50); // Delay added to ensure the calendar has updated
  }

  return (
    <div
      className="diy2-calendar-container"
      style={{
        width: "100%",
      }}>
      <Calendar
        tileClassName={({ date, view }: { date: Date; view: string }) => {
          if (dateHighlight.includes(moment(date).format("YYYY-MM-DD"))) {
            return "highlight";
          }
        }}
        onClickDay={handleDayClick}
        onActiveStartDateChange={handleViewChange}
      />
    </div>
  );
};

export default CalendarControl;
