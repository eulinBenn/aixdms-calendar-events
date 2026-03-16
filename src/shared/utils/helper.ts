import { IPropertyFieldGroupOrPerson } from "@pnp/spfx-property-controls/lib/PropertyFieldPeoplePicker";

export const isUserAvailable = (
  emailId: string,
  users: IPropertyFieldGroupOrPerson[]
): boolean => {
  return users.some((user) => user.email === emailId);
};
export const generateICSContent = ({
  title,
  startDate,
  endDate,
  description,
  location,
}: {
  title: string;
  startDate: string; // Format: YYYY-MM-DDTHH:mm:ss
  endDate: string; // Format: YYYY-MM-DDTHH:mm:ss
  description: string;
  location: string;
}): string => {
  return `
BEGIN:VCALENDAR
VERSION:2.0
CALSCALE:GREGORIAN
BEGIN:VEVENT
DTSTART:${startDate.replace(/[-:]/g, "").split(".")[0]}
DTEND:${endDate.replace(/[-:]/g, "").split(".")[0]}
SUMMARY:${title}
DESCRIPTION:${description}
LOCATION:${location}
STATUS:CONFIRMED
SEQUENCE:0
BEGIN:VALARM
TRIGGER:-PT15M
ACTION:DISPLAY
DESCRIPTION:Reminder
END:VALARM
END:VEVENT
END:VCALENDAR
  `.trim();
};
