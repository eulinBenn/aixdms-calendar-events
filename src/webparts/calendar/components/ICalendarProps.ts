import { DisplayMode } from "@microsoft/sp-core-library";
import { BaseWebPartContext, WebPartContext } from "@microsoft/sp-webpart-base";
import { IServiceProvider } from "../../../shared/services/IServiceProvider";
import { IPropertyFieldGroupOrPerson } from "@pnp/spfx-property-controls/lib/PropertyFieldPeoplePicker";

export interface ICalendarProps {
attributes: {
    webPartHeader: {
      title: string;
      hidden: boolean;
      showSeeAll: boolean;
      showAdmin: boolean;
      headingLevel: string;
      webPartAdmin: IPropertyFieldGroupOrPerson[];
      updateProperty: (value: string) => void;
    };

    listID: string;
    config: {
      filePickerContext: BaseWebPartContext;
      viewAll: boolean;
      filterEvents?: string;
      viewAllUrl?: string;
      url: string;
      listUrl?: string;
      siteName?: string;
      eventSource?: string;
      sharedMailbox?: string;
      color?: string;
      listName?: string;
      borderRadius: number;
      groupId?: string;
      colorText: string;
      ShowIcons: boolean;
      viewType: string;
      groupOptions?: { key: string; text: string }[];
    };
    layout: {
      dragabble: {
        order: string[]; // can be used for z-index if needed
        positions?: { [id: string]: { x: number; y: number } };
        updateOrder: (
          order: string[],
          positions: { [id: string]: { x: number; y: number } }
        ) => void;
      };
    };
  };
  displayMode: DisplayMode;
  provider: IServiceProvider;
  context: WebPartContext;
  isEditMode: boolean;
  ShowViewButton: boolean;
  isLicenseValidAndNotTrial: (isValid: boolean) => boolean;
}
