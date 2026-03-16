import * as React from "react";
import * as ReactDom from "react-dom";
import {
  IPropertyPaneCustomFieldProps,
  PropertyPaneFieldType,
  IPropertyPaneField,
} from "@microsoft/sp-property-pane";

import HeadingDropdown from "../components/HeadingDropdown"; // your React component

export interface IHeadingDropdownProps {
  selected: string;
  onChange: (val: string) => void;
}

export interface IPropertyPaneHeadingDropdownProps
  extends IPropertyPaneCustomFieldProps {
  key: string;
  selected: string;
  onChange: (val: string) => void;
}
const HeadingDropdownPropertyPane = (
  props: IPropertyPaneHeadingDropdownProps
): IPropertyPaneField<IPropertyPaneCustomFieldProps> => {
  return {
    type: PropertyPaneFieldType.Custom,
    targetProperty: props.key,
    properties: {
      key: props.key,
      onRender: (elem: HTMLElement, context?, changeCallback?) => {
        const element = React.createElement(HeadingDropdown, {
          selected: props.selected,
          onChange: (val: string) => {
            props.onChange(val);

            // 👇 This will refresh property pane immediately
            if (changeCallback) {
              changeCallback(val);
            }
          },
        });
        ReactDom.render(element, elem);
      },
      onDispose: (elem: HTMLElement) => {
        ReactDom.unmountComponentAtNode(elem);
      },
    },
  };
};

export default HeadingDropdownPropertyPane;
