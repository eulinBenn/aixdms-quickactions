import * as React from "react";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import styles from "./CreateList.module.scss";
import CreateCustomList from "./createList";
import { Icon } from "@fluentui/react/lib/Icon";
import { DisplayMode } from "@microsoft/sp-core-library";
import { getSP } from "../../services/PnpConfig";
import PlaceHolderListLibrary from "../PlaceHolderListLibrary";
import { IQuicklinksProps } from "../../../webparts/quicklinks/components/IQuicklinksProps";

interface ICreateListExampleProps {
  context: WebPartContext;
  displayMode: DisplayMode;
  QuickilinksItems: IQuicklinksProps;
}

const CreateListitems: React.FC<ICreateListExampleProps> = ({
  context,
  displayMode,
  QuickilinksItems,
}) => {
  const [showplaceholder, setShowPlaceholder] = React.useState(false);

  React.useEffect(() => {
    // Initialize PnPjs with the context when component mounts
    getSP(context);
  }, [context]);

  // 🔑 If "Create List" was clicked, render your PlaceHolderListLibrary component
  if (showplaceholder) {
    return (
      <PlaceHolderListLibrary
        iconName={"FabricFolderLink"}
        context={context}
        displayMode={displayMode}
        type="list"
        libraryOrListName={"Colleague Recognition"}
        referenceLink={""}
        QuicklinksItems={QuickilinksItems}
      />
    );
  }

  return (
    <div style={{ justifyContent: "center", display: "flex" }}>
      <div className={styles.createListbox}>
        <Icon
          iconName="cancel"
          onClick={() => setShowPlaceholder(true)}
          style={{
            position: "absolute",
            top: "15px",
            right: "15px",
            cursor: "pointer",
            color: "white",
            fontSize: "16px",
            zIndex: 1,
          }}
        />
        <h2 className={styles.HeadingBox}>SharePoint List Creation Tool</h2>
        <p style={{ marginTop: "0px" }}>
          Click the button below to create a list with mock data.
        </p>
        <CreateCustomList
          context={context}
          onMockItemsComplete={() => setShowPlaceholder(true)}
        />
      </div>
    </div>
  );
};

export default CreateListitems;
