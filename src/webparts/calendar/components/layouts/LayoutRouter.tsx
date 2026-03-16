import * as React from "react";
import { ICalendarProps } from "../ICalendarProps";

const Calendar01Layout = React.lazy(
  () => import(/* webpackChunkName: "Calendar01Layout" */ "./CalendarLayout")
);

const LayoutRouter: React.FC<ICalendarProps> = (props) => {
  // const { ...childProps } = props;

  return (
    <React.Suspense fallback={<div>Loading...</div>}>
      {Calendar01Layout && <Calendar01Layout {...props} />}
    </React.Suspense>
  );
};
export default LayoutRouter;
