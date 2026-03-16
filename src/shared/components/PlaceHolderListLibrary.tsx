import { DisplayMode } from "@microsoft/sp-core-library";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { Placeholder } from "@pnp/spfx-controls-react";
import React from "react";
import CreateListitems from "./ListCreation/CreateListitems";
import { PrimaryButton } from "@fluentui/react/lib/Button";
import { SPFI } from "@pnp/sp";
import { PermissionKind } from "@pnp/sp/security";
import { getSP } from "../services/PnpConfig";
import { IQuicklinksProps } from "../../webparts/quicklinks/components/IQuicklinksProps";

interface IPlaceHolderListLibraryProps {
  iconName: string;
  context: WebPartContext;
  displayMode: DisplayMode;
  type: "list" | "library" | "ViewType" | "Collection Data";
  referenceLink: string;
  libraryOrListName: string;
  QuicklinksItems: IQuicklinksProps;
}

const PlaceHolderListLibrary = (
  props: IPlaceHolderListLibraryProps
): JSX.Element => {
  const [showCreateList, setShowCreateList] = React.useState(false);
  const [hasPermission, setHasPermission] = React.useState(false);

  const sp: SPFI = getSP(props.context);

  // 🔎 Check permissions on mount
  React.useEffect(() => {
    const checkPermissions = async (): Promise<void> => {
      try {
        const perms = await sp.web.getCurrentUserEffectivePermissions();
        const canManageWeb = sp.web.hasPermissions(
          perms,
          PermissionKind.ManageWeb
        ); // Full Control
        const canEdit = sp.web.hasPermissions(
          perms,
          PermissionKind.EditListItems
        ); // Edit access
        if (canManageWeb || canEdit) {
          setHasPermission(true);
        }
      } catch (err) {
        console.error("Permission check failed:", err);
      }
    };
    checkPermissions().catch((error) => {
      console.error("Failed to check permissions:", error);
    });
  }, []);

  // 🔑 If "Create List" was clicked, render your CreateListitems component
  if (showCreateList) {
    return (
      <CreateListitems
        context={props.context}
        displayMode={props.displayMode}
        QuickilinksItems={props.QuicklinksItems}
      />
    );
  }

  return (
    <>
      {props.QuicklinksItems.attributes.config.dataSource === "collection" ? (
        <Placeholder
          iconName={props.iconName || "Edit"}
          iconText={props.libraryOrListName || "Collection Data"}
          description={(defaultClassNames) => (
            <ul
              className={`${defaultClassNames} webpartInformation`}
              style={{ textAlign: "left" }}>
              <li>
                <i>
                  This web part requires the{" "}
                  <b>Collection Data property pane field</b> to be configured.
                </i>
                <br />
                <i>
                  If you have not configured it yet, please open the{" "}
                  <b>property pane</b> and add the required data.
                </i>
              </li>
              <li>
                <b>Edit</b> the page and configure the{" "}
                <b>Collection Data property pane field</b> from the property
                pane to display the{" "}
                <b>{props.libraryOrListName || "configured data"}</b>.
              </li>
            </ul>
          )}
          buttonLabel="Configure"
          hideButton={props.displayMode === DisplayMode.Read}
          onConfigure={props.context.propertyPane.open}
        />
      ) : (
        <Placeholder
          iconName={props.iconName || "Edit"}
          iconText={props.libraryOrListName || "List"}
          description={(defaultClassNames) => (
            <ul
              className={`${defaultClassNames} webpartInformation`}
              style={{ textAlign: "left" }}>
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
                  , create the required list with the necessary columns in your
                  SharePoint site.
                </i>

                {/* ✅ Show button only if user has permission */}
                {hasPermission && (
                  <PrimaryButton
                    text={`Create List`}
                    style={{ marginTop: "12px" }}
                    onClick={() => setShowCreateList(true)}
                  />
                )}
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
      )}
    </>
  );
};

export default PlaceHolderListLibrary;
