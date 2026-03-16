import React from 'react';
import ReactDom from 'react-dom';
import { DisplayMode, Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  IPropertyPaneField,
  IPropertyPaneGroup,
  IPropertyPaneTextFieldProps,
  PropertyPaneDropdown,
  PropertyPaneLink,
  PropertyPaneSlider,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import Calendar from './components/Calendar';
import { ICalendarProps } from './components/ICalendarProps';
import { IServiceProvider } from '../../shared/services/IServiceProvider';
import SharepointServiceProvider from '../../shared/services/ServiceProvider';
import HeadingDropdownPropertyPane from '../../shared/propertyPane/HeadingDropdownPropertyPane';
import { strWebPartTitle, strWebPartShowAdminLabel, GroupNameHeader, strWebPartTitleHiddenLabel, strWebPartSeeAllLabel, GroupNameComponent, GroupNameAdmin } from 'CalendarWebPartStrings';
import { IPropertyFieldGroupOrPerson, PrincipalType, PropertyFieldPeoplePicker } from '@pnp/spfx-property-controls/lib/PropertyFieldPeoplePicker';
import { PropertyFieldColorPicker, PropertyFieldColorPickerStyle } from '@pnp/spfx-property-controls/lib/PropertyFieldColorPicker';
import { PropertyPaneWebPartInformation } from '@pnp/spfx-property-controls/lib/PropertyPaneWebPartInformation';
import { PropertyFieldListPicker, PropertyFieldListPickerOrderBy } from '@pnp/spfx-property-controls/lib/PropertyFieldListPicker';

export interface ICalendarWebPartProps {
  webPartHeaderHidden: boolean;
  showAdmin: boolean;
  webPartAdmin: IPropertyFieldGroupOrPerson[];
  showSeeAll: boolean;
  title: string;
  lists: string;
  url?: string;
  viewAllUrl?: string;
  viewAll: boolean;
  filterEvents?: string;
  listUrl?: string;
  siteName?: string;
  eventSource?: string;
  color?: string;
  listName?: string;
  ShowViewButton: boolean;
  parentSiteName?: string;
  hubSiteName?: string;
  isLicenseValidValue: boolean;
  borderRadius: number;
  colorText: string;
  headingLevel: string;
  viewType: string;
  groupOptions?: { key: string; text: string }[];
  groupId?: string;
  ShowIcons: boolean;
  sharedMailbox?: string;
  order: string[];
  positions?: { [id: string]: { x: number; y: number } };
}

export default class CalendarWebPart extends BaseClientSideWebPart<ICalendarWebPartProps> {

  private _serviceProvider: IServiceProvider;

  public render(): void {
    this.properties.parentSiteName =
      window.location.pathname?.split("/sites/")[1];

    this.properties.hubSiteName = this.properties.parentSiteName?.split("/")[1];

    const upcomingEventsProps: ICalendarProps = {
      attributes: {
        webPartHeader: {
          title: this.properties.title,
          headingLevel: this.properties.headingLevel,
          hidden: this.properties.webPartHeaderHidden,
          showSeeAll: this.properties.showSeeAll,
          showAdmin: this.properties.showAdmin,
          webPartAdmin: this.properties.webPartAdmin,
          updateProperty: (value: string) => {
            this.properties.title = value;
          },
        },

        listID: this.properties.lists,
        config: {
          filePickerContext: this.context,
          viewAll: this.properties.viewAll,
          filterEvents: this.properties.filterEvents,
          viewAllUrl: this.properties.viewAllUrl,
          url: this.context.pageContext.web.absoluteUrl,
          listUrl: this.properties.listUrl,
          siteName: this.properties.siteName,
          listName: this.properties.listName,
          colorText: this.properties.colorText,
          groupId: this.properties.groupId,
          borderRadius: this.properties.borderRadius,
          color: this.properties.color || "#fffff",
          viewType: this.properties.viewType,
          ShowIcons: this.properties.ShowIcons,
          eventSource: this.properties.eventSource,
          sharedMailbox: this.properties.sharedMailbox,
          groupOptions: this.properties.groupOptions,
        },
        layout: {
          dragabble: {
            order: this.properties.order || ["profile", "announcement"],
            positions: this.properties.positions || {},
            updateOrder: (
              order: string[],
              positions: { [id: string]: { x: number; y: number } } | undefined
            ) => {
              this.properties.order = order;
              this.properties.positions = positions;
            },
          },
        },
      },
      displayMode: this.displayMode,
      provider: this._serviceProvider,
      context: this.context,
      isEditMode: this.displayMode === DisplayMode.Edit,
      ShowViewButton: this.properties.ShowViewButton,
      isLicenseValidAndNotTrial: (isValid: boolean) => {
        this.properties.isLicenseValidValue = isValid;
        this.context.propertyPane.refresh();
        return isValid;
      },
    };

    const element: React.ReactElement = React.createElement(
      Calendar,
      upcomingEventsProps
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    this._serviceProvider = new SharepointServiceProvider(this.context);
    // this.dialogContainer = createDialogContainer();
    this.loadGroups().catch(console.error);
    return Promise.resolve();
  }

  private async loadGroups(): Promise<void> {
    const client = await this.context.msGraphClientFactory.getClient("3");
    const response = await client
      .api("/me/memberOf/microsoft.graph.group")
      .select("id,displayName,mail")
      .get();
    this.properties.groupOptions = response.value.map((g: any) => ({
      key: g.id,
      text: g.mail || g.displayName, // Show mail if available, else displayName
    }));

    this.context.propertyPane.refresh();
  }

  public _renderEventSource(): any[] {
    if (this.properties.eventSource === "list") {
      return [
        PropertyFieldListPicker("lists", {
          label: "Select events list",
          selectedList: this.properties.lists,
          includeHidden: false,
          orderBy: PropertyFieldListPickerOrderBy.Title,
          disabled: false,
          onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
          properties: this.properties,
          context: this.context,
          deferredValidationTime: 0,
          key: "listPickerFieldId",
          baseTemplate: 106,
        }),
        PropertyPaneLink("addItem", {
          text: "Add new Event",
          href: `${this.context.pageContext.site.absoluteUrl}/_layouts/15/Event.aspx?ListGuid=${this.properties.lists}&Mode=Edit`,
          target: "_blank",
        }),
        PropertyPaneLink("editItem", {
          text: "Edit Events",
          href: `${this.context.pageContext.site.absoluteUrl}/Lists/Events/calendar.aspx`,
          target: "_blank",
        }),
      ];
    } else if (this.properties.eventSource === "sharedMailbox") {
      return [
        PropertyPaneTextField("sharedMailbox", {
          label: "Shared Mailbox UPN",
          description:
            "Provide Shared Mailbox email (if Shared Mailbox is selected)",
        }),
      ];
    } else if (this.properties.eventSource === "groupMailbox") {
      return [
        PropertyPaneDropdown("groupId", {
          label: "Select Group Mailbox",
          options: this.properties.groupOptions || [
            { key: "", text: "Loading..." },
          ],
        }),
      ];
    } else {
      return [];
    }
  }
  public _webPartHeaderHeadingLevel(): IPropertyPaneField<any>[] {
    if (this.properties.webPartHeaderHidden === false) {
      return [
        HeadingDropdownPropertyPane({
          key: "headingLevel",
          selected: this.properties.headingLevel || "normal",
          onChange: (val: string) => {
            this.properties.headingLevel = val;
            this.render(); // re-render web part with new heading level
          },
          onRender: (elem: HTMLElement) => {
            // Implement your custom rendering logic here if needed, or leave empty for default
          },
        }),
        PropertyPaneTextField("title", {
          label: strWebPartTitle,
        }),
      ];
    } else {
      return [];
    }
  }

    public _renderLayout(): any[] {
    if (this.properties.viewType === "Layout4") {
      return [];
    } else {
      return [
        PropertyPaneToggle("ShowIcons", {
          label: "Show Icons",
          checked: this.properties.ShowIcons,
          onText: "Yes",
          offText: "No",
        }),
        PropertyPaneToggle("viewAll", {
          label: "Show Calendar",
          checked: this.properties.viewAll,
          onText: "Yes",
          offText: "No",
        }),
        PropertyPaneSlider("borderRadius", {
          label: "Border Radius",
          min: 0,
          max: 50,
          step: 1,
          value: this.properties.borderRadius,
        }),
        PropertyFieldColorPicker("color", {
          label: "Background Color",
          selectedColor: this.properties.color || "#fffff",
          onPropertyChange: this.onPropertyPaneFieldChanged,
          properties: this.properties,
          disabled: false,
          debounce: 1000,
          isHidden: false,
          alphaSliderHidden: false,
          style: PropertyFieldColorPickerStyle.Full,
          iconName: "Precipitation",
          key: "colorFieldId",
        }),
        PropertyFieldColorPicker("colorText", {
          label: "Text Color",
          selectedColor: this.properties.colorText || "#00000",
          onPropertyChange: this.onPropertyPaneFieldChanged,
          properties: this.properties,
          disabled: false,
          debounce: 1000,
          isHidden: false,
          alphaSliderHidden: false,
          style: PropertyFieldColorPickerStyle.Full,
          iconName: "Precipitation",
          key: "colorFieldIdtext",
        }),
        PropertyPaneDropdown("filterEvents", {
          label: "Filter Events",
          options: [
            {
              key: "UpcomingEvents",
              text: "Upcoming Events",
            },
            {
              key: "Previous3months",
              text: "Previous 3 months + upcoming events",
            },
            {
              key: "Previous6months",
              text: "Previous 6 months + upcoming events",
            },
            {
              key: "Previous12months",
              text: "Previous 12 months + upcoming events",
            },
          ],
        }),
        PropertyPaneWebPartInformation({
          description: `Past events will be displayed on the calendar. On selection of dates, the event details will show. By default, Only the upcoming events is displayed on load `,
          key: "upcomingEventsInfo",
        }),
      ];
    }
  }

    public _renderViewAllUrl(
    toggle: boolean
  ): IPropertyPaneField<IPropertyPaneTextFieldProps>[] {
    if (toggle === true) {
      return [
        PropertyPaneTextField("viewAllUrl", {
          label: "View All Url",
          value: this.properties.viewAllUrl,
        }),
      ];
    } else {
      return [];
    }
  }

    private getPropertPaneWebpartInfoGroups(): IPropertyPaneGroup[] {
    const adminControl = this.properties.showAdmin
      ? [
          PropertyFieldPeoplePicker("webPartAdmin", {
            label: strWebPartShowAdminLabel,
            initialData: this.properties.webPartAdmin,
            allowDuplicate: false,
            principalType: [PrincipalType.Users],
            context: this.context,
            properties: this.properties,
            deferredValidationTime: 0,
            key: "adminPickerId",
            onPropertyChange: this.onPropertyPaneFieldChanged,
          }),
        ]
      : [];
    return [
      {
        isCollapsed: true,
        groupName: GroupNameHeader,
        groupFields: [
          PropertyPaneToggle("webPartHeaderHidden", {
            label: strWebPartTitleHiddenLabel,
            onText: "Hide",
            offText: "Show",
          }),
          ...this._webPartHeaderHeadingLevel(),

          PropertyPaneToggle("showSeeAll", {
            label: strWebPartSeeAllLabel,
            onText: "Show",
            offText: "Hide",
          }),
          ...this._renderViewAllUrl(this.properties.viewAll),
        ],
      },
      {
        isCollapsed: false,
        groupName: GroupNameComponent,
        groupFields: [
          PropertyPaneDropdown("viewType", {
            label: "Layout",
            options: [
              { key: "Horizontal", text: "Horizontal View" },
              { key: "Vertical", text: "Vertical View" },
            ],
            selectedKey: this.properties.viewType,
          }),
          PropertyPaneDropdown("eventSource", {
            label: "Select the option Events",
            options: [
              { key: "list", text: "Events from SharePoint List" },
              { key: "sharedMailbox", text: "Events from Shared Mailbox" },
              { key: "currentUser", text: "Events from Current User Outlook" },
              { key: "groupMailbox", text: "Events from Group Mailbox" },
            ],
          }),
          ...this._renderEventSource(),
          ...this._renderLayout(),
        ],
      },

      // Admin group
      {
        groupName: GroupNameAdmin,
        isCollapsed: true,
        groupFields: [
          PropertyPaneToggle("showAdmin", {
            label: strWebPartShowAdminLabel,
            onText: "Show",
            offText: "Hide",
          }),
          ...adminControl,
        ],
      }
    ];
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          displayGroupsAsAccordion: true,
          header: {
            description:
              "Unified Scheduling: Display company events, meetings, and important dates.\nSimple View: A clear calendar layout without unnecessary embellishment",
          },
          groups: [...this.getPropertPaneWebpartInfoGroups()],
        },
      ]
    };
  }
}
