import React from "react";
import { ICalendarProps } from "./ICalendarProps";
import LayoutRouter from "./layouts/LayoutRouter";

const CalendarUpcomingEvents: React.FC<ICalendarProps> = (
  props
) => {
  return (
    <>
      <div>
        {props.attributes.config.viewType === "Horizontal" ||
        props.attributes.config.viewType === "Vertical" ? (
          <LayoutRouter {...props} />
        ) : (
          <div className="calendar-config-card warning">
            <div className="card-icon">⚠️</div>
            <div className="card-content">
              <h3>Configuration Required</h3>
              <p>
                Select a data source and layout in the property pane to display
                calendar events.
              </p>
            </div>
          </div>
        )}
      </div>
    </>
  );
};

export default CalendarUpcomingEvents;