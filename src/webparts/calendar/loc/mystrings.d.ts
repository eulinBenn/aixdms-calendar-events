declare interface ICalendarWebPartStrings {
  GroupNameHeader: string;
  GroupNameLayout: string;
  GroupNameComponent: string;
  GroupNameAdmin: string;
  GroupNameAbout: string;
  GroupNameList: string;
  GroupNameInformation: string;
  //header
  strWebPartTitle: string;
  strWebPartTitlePlaceholder: string;
  strWebPartTitleHiddenLabel: string;
  strWebPartSeeAllLabel: string;
  strWebPartShowAdminLabel: string;
  strSeeAll: string;
  //list
  SelectListText: string;
  PropertyPaneDescription: string;
  BasicGroupName: string;
  DescriptionFieldLabel: string;
  AppLocalEnvironmentSharePoint: string;
  AppLocalEnvironmentTeams: string;
  AppLocalEnvironmentOffice: string;
  AppLocalEnvironmentOutlook: string;
  AppSharePointEnvironment: string;
  AppTeamsTabEnvironment: string;
  AppOfficeEnvironment: string;
  AppOutlookEnvironment: string;
  UnknownEnvironment: string;
  DocumentationLink: string;
}

declare module 'CalendarWebPartStrings' {
  const strings: ICalendarWebPartStrings;
  export = strings;
}
