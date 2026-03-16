import * as React from "react";
import { Dropdown, IDropdownOption } from "@fluentui/react/lib/Dropdown";

export interface IHeadingDropdownProps {
  selected: string;
  onChange: (val: string) => void;
}

const HeadingDropdown: React.FC<IHeadingDropdownProps> = (props) => {
  const options: IDropdownOption[] = [
    { key: "h1", text: "Heading 1" },
    { key: "h2", text: "Heading 2" },
    { key: "h3", text: "Heading 3" },
    { key: "h4", text: "Heading 4" },
    { key: "normal", text: "Normal" },
  ];

  return (
    <Dropdown
      label="Choose title heading level"
      selectedKey={props.selected}
      onChange={(_, option) => props.onChange(option?.key as string)}
      options={options}
      onRenderOption={(option) => {
        switch (option?.key) {
          case "h1":
            return (
              <span style={{ fontSize: 28, fontWeight: 600 }}>Heading 1</span>
            );
          case "h2":
            return (
              <span style={{ fontSize: 24, fontWeight: 600 }}>Heading 2</span>
            );
          case "h3":
            return (
              <span style={{ fontSize: 20, fontWeight: 600 }}>Heading 3</span>
            );
          case "h4":
            return (
              <span style={{ fontSize: 16, fontWeight: 600 }}>Heading 4</span>
            );
          default:
            return <span style={{ fontSize: 14 }}>Normal</span>;
        }
      }}
    />
  );
};

export default HeadingDropdown;
