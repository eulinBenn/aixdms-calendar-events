import { DisplayMode } from "@microsoft/sp-core-library";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import React from "react";

/**
 * Props for the PlaceHolderListLibrary component:
 * - iconName: Icon to show in the placeholder
 * - context: SPFx web part context
 * - displayMode: Display mode of the web part (Read/Edit)
 * - type: Source type - 'list' or 'library'
 * - referenceLink: Help/documentation link for creating the list/library
 * - libraryOrListName: Name of the SharePoint list or library
 */
interface IPlaceHolderListLibraryProps {
  iconName: string;
  context: WebPartContext;
  displayMode: DisplayMode;
  type: "list" | "library";
  referenceLink: string;
  libraryOrListName: string;
}

const PlaceHolderListLibrary = (
  props: IPlaceHolderListLibraryProps
): JSX.Element => {
  return (
    <Placeholder
      iconName={props.iconName || "Edit"}
      iconText={props.libraryOrListName || "List"}
      description={(defaultClassNames:string) => (
        <ul className={`${defaultClassNames} webpartInformation`}>
          <li>
            <i>
              This web part requires a{" "}
              <b>
                {props.libraryOrListName} {props.type}
              </b>{" "}
              to be selected.{" "}
            </i>
            <br />
            <i>
              {"If you don't have a "}
              <b>
                {props.libraryOrListName} {props.type}
              </b>
              , please create one in your SharePoint site with the required
              columns.{" "}
              <a
                href={
                  props.referenceLink
                }
                target="_blank"
                rel="noopener noreferrer">
                Refer here
              </a>
              .
            </i>
          </li>

          <li>
            <b>Edit</b> the page and select a{" "}
            <b>
              {props.libraryOrListName} {props.type}
            </b>{" "}
            from the property pane to display the{" "}
            <b>{props.libraryOrListName}</b>.
          </li>
        </ul>
      )}
      buttonLabel="Configure"
      hideButton={props.displayMode === DisplayMode.Read}
      onConfigure={props.context.propertyPane.open}
    />
  );
};

export default PlaceHolderListLibrary;