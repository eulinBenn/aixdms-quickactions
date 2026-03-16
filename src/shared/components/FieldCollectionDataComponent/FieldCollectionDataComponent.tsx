import * as React from "react";
import {
  FieldCollectionData,
  ICustomCollectionField,
} from "@pnp/spfx-controls-react/lib/FieldCollectionData";
import { WebPartContext } from "@microsoft/sp-webpart-base";

export interface IFieldCollectionDataComponentProps {
  id?: string;
  value: unknown[];
  fields: ICustomCollectionField[];
  onChanged: (newValue: unknown[]) => void;
  context: WebPartContext;
  panelHeader?: string;
  manageBtnLabel?: string;
  enableSorting?: boolean;
  disableItemCreation?: boolean;
  disableItemDeletion?: boolean;
  disabled?: boolean;
}

const FieldCollectionDataComponent: React.FC<
  IFieldCollectionDataComponentProps
> = (props: IFieldCollectionDataComponentProps) => {
  return (
    <div
      id={props.id || "hidden-collection-container"}
      style={{
        display: "none",
        position: "absolute",
        top: "-9999px",
      }}>
      <FieldCollectionData
        key={`collection-${props.id || "default"}`}
        label=""
        panelHeader={props.panelHeader || "Manage Items"}
        manageBtnLabel={props.manageBtnLabel || "Manage Items"}
        value={props.value}
        enableSorting={
          props.enableSorting !== undefined ? props.enableSorting : true
        }
        disableItemCreation={
          props.disableItemCreation !== undefined
            ? props.disableItemCreation
            : false
        }
        disableItemDeletion={
          props.disableItemDeletion !== undefined
            ? props.disableItemDeletion
            : false
        }
        context={props.context}
        fields={props.fields}
        onChanged={props.onChanged}
        disabled={props.disabled !== undefined ? props.disabled : false}
      />
    </div>
  );
};

export default FieldCollectionDataComponent;
