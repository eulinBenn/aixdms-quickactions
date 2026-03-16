import * as React from "react";
import SvgImage from "../../../../shared/components/SvgImage";
import {
  IQuickLinkCollectionItem,
  IQuickLinkItem,
} from "../../../../shared/models/IObject";
import {
  extractSPErrorMessage,
  isUserAvailable,
} from "../../../../shared/utils/helper";
import { getRandomIcon } from "../../../../shared/utils/icons";
import "./../QuickLinks.css";
import { MessageBar, MessageBarType } from "@fluentui/react/lib/MessageBar";
import { Link } from "@fluentui/react/lib/Link";
import { Icon } from "@fluentui/react/lib/Icon";
import { IconButton } from "@fluentui/react/lib/Button";
import PlaceHolderListLibrary from "../../../../shared/components/PlaceHolderListLibrary";
import styles from "../Quicklinks.module.scss";
import { IQuicklinksProps } from "../IQuicklinksProps";

interface IAudienceMember {
  email?: string;
  id?: string;
  Id?: number;
}

interface IAudienceItem {
  Id: number;
}

// --- Data Fetching Hook ---
function useQuickLinksData(props: IQuicklinksProps): {
  data: IQuickLinkItem[];
  collectionData: IQuickLinkCollectionItem[];
  statusMsg: string;
  listName: string;
  isLoading: boolean;
} {
  const [data, setData] = React.useState<IQuickLinkItem[]>([]);
  const [collectionData, setCollectionData] = React.useState<
    IQuickLinkCollectionItem[]
  >([]);
  const [statusMsg, setStatusMsg] = React.useState("");
  const [listName, setListName] = React.useState("");
  const [isLoading, setIsLoading] = React.useState<boolean>(true);

  const fetchItems = async (): Promise<void> => {
    try {
      setIsLoading(true);
      const userId = await props.provider.getCurrentUserId();
      const userEmail = await props.provider.getCurrentUserEmailID();
      const groupIds = await props.provider.getCurrentUserGroups();
      const allItems = await props.provider.getQuickLinkListItems(
        props?.attributes?.config?.listID,
        props?.attributes.layout.itemsDisplay
      );
      const visibleCollectionItems = (props.attributes.config.collectionData ?? []).filter(
        (item: IQuickLinkCollectionItem) => {
          let audience: IAudienceMember[] = [];
          try {
            audience = item?.peopleWrapper
              ? typeof item.peopleWrapper === "string"
                ? JSON.parse(item.peopleWrapper)
                : item.peopleWrapper
              : [];
          } catch {
            console.warn("Invalid peopleWrapper format:", item.peopleWrapper);
            audience = [];
          }
          if (!audience || audience.length === 0) {
            return true;
          }
          const currentUserEmail = userEmail?.toLowerCase();
          const audienceEmails: string[] = audience.map(
            (a: IAudienceMember) =>
              a.email?.toLowerCase() ||
              a.id?.toLowerCase() ||
              (a as unknown as string)?.toLowerCase()
          );
          return audienceEmails.includes(currentUserEmail);
        }
      );
      setCollectionData(visibleCollectionItems);
      const visibleItems = allItems.filter((item: IQuickLinkItem) => {
        const audience = item?.TargetAudience;
        if (!audience || (Array.isArray(audience) && audience.length === 0)) {
          return true;
        }
        if (!Array.isArray(audience)) {
          const a = audience as unknown as IAudienceItem;
          return a.Id === userId || groupIds.includes(a.Id);
        }
        const audienceIds: number[] = (audience as IAudienceItem[]).map(
          (a) => a.Id
        );
        return (
          audienceIds.includes(userId) ||
          audienceIds.some((id: number) => groupIds.includes(id))
        );
      });
      setData(visibleItems);
      setStatusMsg(
        visibleItems.length > 0 ? "" : "No links available for your access"
      );
    } catch (error) {
      console.error("Error fetching quicklinks items:", error);
      setData([]);
      const errorMsg = extractSPErrorMessage(error);
      setStatusMsg(
        errorMsg?.includes("does not exist")
          ? "The selected list does not meet the required columns."
          : errorMsg
      );
    } finally {
      setIsLoading(false);
    }
  };

  const fetchListName = async (): Promise<void> => {
    try {
      const response = await props.provider.getListName(
        props.attributes.config.listID
      );
      setListName(response);
    } catch (error) {
      console.error("Error fetching Team Carousel", error);
    }
  };

  React.useEffect(() => {
    fetchItems().catch(() => { });
    fetchListName().catch(() => { });
  }, [props.attributes.config.listID, props.attributes.config.collectionData, props.attributes.layout.itemsDisplay]);

  return { data, collectionData, statusMsg, listName, isLoading };
}

// --- Header Render Function ---
function renderHeader(props: IQuicklinksProps, listName: string): JSX.Element {
  const headerTitle =
    props?.attributes?.webPartHeader?.showWebpartTitle &&
      props?.attributes?.webPartHeader?.title
      ? props?.attributes?.webPartHeader?.title
      : "";

  const headingLevel = props.attributes.webPartHeader.headingLevel || "h4";
  const HeadingTag = headingLevel === "normal" ? "p" : headingLevel;

  return (
    <div className={styles.header}>
      <div className={styles.contentBox__heading}>
        {React.createElement(
          HeadingTag,
          { className: styles.WebPartTitle },
          headerTitle
        )}
      </div>
      {props?.attributes?.webPartHeader?.showWebpartTitle &&
        props?.attributes?.webPartHeader?.title !== "" &&
        props?.attributes?.webPartHeader?.showAdmin &&
        props?.attributes?.webPartHeader?.webPartAdmin !== undefined &&
        isUserAvailable(
          props?.context?.pageContext?.user?.email,
          props?.attributes?.webPartHeader?.webPartAdmin
        ) && (
          <Link
            href={
              props?.context.pageContext.web.serverRelativeUrl +
              "/Lists/" +
              listName +
              "/AllItems.aspx" || `/Lists/${listName}/AllItems.aspx`
            }>
            <IconButton
              iconProps={{ iconName: "Settings" }}
              className={styles.adminButton}
              title="Admin"
              ariaLabel="Admin"
            />
          </Link>
        )}
    </div>
  );
}

// --- Collection View Render Function ---
function renderCollectionView(
  props: IQuicklinksProps,
  collectionData: IQuickLinkCollectionItem[]
): JSX.Element {
  if (!collectionData || collectionData.length === 0) {
    return (
      <PlaceHolderListLibrary
        iconName={"Database"}
        context={props.context}
        displayMode={props.displayMode}
        type="Collection Data"
        libraryOrListName={"Quick Links"}
        referenceLink={""}
        QuicklinksItems={props}
      />
    );
  }
  return (
    <>
      {collectionData.map((item: IQuickLinkCollectionItem, index) => (
        <Link
          href={item?.url}
          target={item.target === "Open in New Tab" ? "_blank" : "_self"}
          data-interception="off"
          rel={
            item.target === "Open in New Tab"
              ? "noopener noreferrer"
              : undefined
          }
          style={{
            textAlign: props.attributes.layout.alignment as
              | "left"
              | "right"
              | "center"
              | "justify"
              | undefined,
            textDecoration: "none",
            borderRadius: props.attributes.layout.selectedLayout === "circle" ? "50%" : "20px",
            height: props.attributes.layout.selectedLayout === "circle" ? "7rem" : "120px",
            boxShadow:
              "rgba(50, 50, 93, 0.25) 0px 6px 12px -2px, rgba(0, 0, 0, 0.3) 0px 3px 7px -3px",
          }}
          className={`${styles.quickLinkItem} qlitem02`}
          key={index}>
          <div className={styles.container} >
            <div>
              {item.Iconfile ? (
                item.Iconfile.endsWith(".svg") ? (
                  <SvgImage filePath={item.Iconfile} provider={props.provider} />
                ) : (
                  <img
                    src={item.Iconfile}
                    alt={item.title}
                    style={{ width: 32, height: 32 }}
                  />
                )
              ) : (
                <Icon iconName={getRandomIcon()} className={styles.mockIcon} />
              )}
            </div>
            <div className={styles.title} title={item.title}>
              {item.title}
            </div>
          </div>
        </Link>
      ))}
    </>
  );
}

// --- List View Render Function ---
function renderListView(
  props: IQuicklinksProps,
  data: IQuickLinkItem[],
  statusMsg: string,
  isLoading: boolean
): JSX.Element {
if (isLoading) {
  return <div style={{textAlign:"center", display:"flex", alignItems:"center", verticalAlign:"center",  }}>Loading...</div>
}

  if (statusMsg !== "") {
    return (
      <MessageBar
        messageBarType={
          statusMsg.includes("No data found")
            ? MessageBarType.info
            : MessageBarType.error
        }
        isMultiline={true}>
        {statusMsg.includes("No data found") ? (
          <>
            No data found,Please add some data
            <Link
              href={
                props?.context.pageContext.web.serverRelativeUrl +
                "/Lists/" +
                props.attributes.config.listName +
                "/AllItems.aspx" || `/Lists/${props.attributes.config.listName}/AllItems.aspx`
              }
              target="_blank"
              underline
            />
          </>
        ) : (
          <>
            {statusMsg}
            {!statusMsg.includes("No data found") && (
              <Link target="_blank" underline />
            )}
          </>
        )}
      </MessageBar>
    );
  }
  if (!data || data.length === 0) {
    return (
      <div className="flex flex-col items-center justify-center p-8 border rounded-2xl shadow-sm bg-gray-50">
        <span className="text-gray-400 text-5xl mb-3">
          <i className="ms-Icon ms-Icon--Database" aria-hidden="true" />
        </span>
        <h3 className="text-lg font-semibold text-gray-700">
          No Data Available
        </h3>
      </div>
    );
  }
  return (
    <>
      {data.map((item: IQuickLinkItem, index) => {
        const isSvg =
          item?.AttachmentFiles?.[0]?.FileName?.toLowerCase().endsWith(".svg");
        return (
          <Link
            href={item.URL?.Url}
            target={
              item.TargetWindow === "Open in New Tab" ? "_blank" : "_self"
            }
            data-interception="off"
            rel={
              item.TargetWindow === "Open in New Tab"
                ? "noopener noreferrer"
                : undefined
            }
            style={{
              textAlign: props.attributes.layout.alignment as
                | "left"
                | "right"
                | "center"
                | "justify"
                | undefined,
              textDecoration: "none",
              borderRadius: props.attributes.layout.selectedLayout === "circle" ? "50%" : "16px",
              height: props.attributes.layout.selectedLayout === "circle" ? "7.5rem" : "104px",
              width: props.attributes.layout.selectedLayout === "circle" ? "7.5rem" : "160px",  
              boxShadow: props.attributes.layout.enableBoxshadow
                ? "rgba(50, 50, 93, 0.25) 0px 6px 12px -2px, rgba(0, 0, 0, 0.3) 0px 3px 7px -3px"
                : "none",
            }}
            className={`${styles.quickLinkItem} qlitem02`}
            key={index}>
            <div className={styles.container} >
              <div>
                {isSvg ? (
                  <SvgImage
                    filePath={item?.AttachmentFiles?.[0]?.ServerRelativeUrl || ""}
                    provider={props.provider}
                  />
                ) : item?.AttachmentFiles &&
                  item?.AttachmentFiles?.[0]?.ServerRelativeUrl ? (
                  <img
                    src={
                      (item?.AttachmentFiles &&
                        item?.AttachmentFiles?.[0]?.ServerRelativeUrl) ||
                      "https://static2.sharepointonline.com/files/fabric/assets/itemTypes/16/unknown.svg"
                    }
                    alt={item.Title}
                  />
                ) : (
                  <Icon iconName={getRandomIcon()} className={styles.mockIcon} />
                )}
              </div>
              <div className={styles.title} title={item.Title}>
                {item.Title}
              </div>
            </div>
          </Link>
        );
      })}
    </>
  );
}

// --- Main Component ---
const QuickLinks02Layout: React.FC<IQuicklinksProps> = (
  props: IQuicklinksProps
): JSX.Element => {
  const { data, collectionData, statusMsg, listName, isLoading } =
    useQuickLinksData(props);

  React.useEffect(() => {
    if (document) {
      document.body.style.setProperty(
        "--ql02-text-color",
        props.attributes.appearance.selectedColors?.themePrimary || null
      );
      document.body.style.setProperty(
        "--ql02-bg-color-hover",
        props.attributes.appearance.selectedColors?.backgroundColor || null
      );
      document.body.style.setProperty(
        "--ql02-webpart-title-text",
        props.attributes.appearance.selectedColorstxt?.themePrimary || null
      );
    }
  }, [
    props.attributes.appearance.selectedColors?.backgroundColor,
    props.attributes.appearance.selectedColors?.themePrimary,
    props.attributes.appearance.selectedColorstxt?.themePrimary,
  ]);

  const enableBorderStyle = {
    border: props.attributes.layout.enableBorder ? "2px solid #dbe2e7" : "none",
    padding: props.attributes.layout.enableBorder ? "16px" : "0px",
  };

  if (!props.attributes.config.listID) {
    return (
      <PlaceHolderListLibrary
        iconName={"FabricFolderLink"}
        context={props.context}
        displayMode={props.displayMode}
        type="list"
        libraryOrListName={"Quick Links"}
        referenceLink={""}
        QuicklinksItems={props}
      />
    );
  }

  // const getGridTemplate = (): string => {
  //   if (collectionData.length === 0 && props.attributes.config.dataSource === "collection") {
  //     return "1fr";
  //   }
  //   if (props.attributes.layout.selectedLayout === "circle") {
  //     return "repeat(auto-fill, minmax(139px, 1fr))";
  //   }
  //   return "repeat(auto-fill, minmax(175px, 1fr))";
  // };

  return (

    <div style={enableBorderStyle}>
      {renderHeader(props, listName)}
      <section
        className={`${styles.quickLink}`}
        style={{
          marginTop:
            props?.attributes?.webPartHeader?.title !== "" ? "6px" : "",
        }}>
        {props.attributes.config.dataSource === "collection"
          ? renderCollectionView(props, collectionData)
          : renderListView(props, data, statusMsg, isLoading)}
      </section>
    </div>
  );
};

export default QuickLinks02Layout;