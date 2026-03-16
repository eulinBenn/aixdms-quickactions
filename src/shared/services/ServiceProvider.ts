import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/site-users/web";
import "@pnp/sp/site-groups/web";
import { IServiceProvider } from "../services/IServiceProvider";
import { BaseWebPartContext, WebPartContext } from "@microsoft/sp-webpart-base";
import { getSP } from "./PnpConfig";
import { IQuickLinkItem } from "../models/IObject";

export default class SharePointServiceProvider implements IServiceProvider {
  private _sp: SPFI;
  _webPartContext: BaseWebPartContext;
  _webAbsoluteUrl: string;
  constructor(_context: WebPartContext) {
    this._webPartContext = _context;
    this._webAbsoluteUrl = _context.pageContext.web.absoluteUrl;
    this._sp = getSP(_context);
  }
  public async getListName(listID: string): Promise<string> {
    if (!listID) return "";
    const listName = await this._sp.web.lists
      .getById(listID)
      .select("EntityTypeName", "RootFolder/Name")
      .expand("RootFolder")();
    const rootListName = listName.RootFolder.Name;
    const customListName = listName.EntityTypeName.replace(
      /List(?:Item|List)?$/g,
      ""
    ).replace(/_x0020_/g, " ");

    return rootListName || customListName;
  }
  public async getFileContent(filePath: string): Promise<string> {
    const fileContent = await this._sp.web.getFileByUrl(filePath).getText();
    return fileContent;
  }
  public async getCurrentUserGroups(): Promise<number[]> {
    const currentUser = await this._sp.web.currentUser();
    const groups = await this._sp.web.siteUsers
      .getById(currentUser.Id)
      .groups();
    return groups.map((g) => g.Id);
  }
  public async getCurrentUserId(): Promise<number> {
    const currentUser = await this._sp.web.currentUser();
    return currentUser.Id;
  }
  public async getCurrentUserEmailID(): Promise<string> {
    const currentUser = await this._sp.web.currentUser();
    return currentUser.Email;
  }
  private isValidGuid(guid: string): boolean {
    const guidRegex =
      /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
    return guidRegex.test(guid);
  }
  // Quick Links List
  public async getQuickLinkListItems(
    listID: string,
    itemsDisplay?: number
  ): Promise<IQuickLinkItem[]> {
    if (!listID || !this.isValidGuid(listID)) {
      console.warn(
        "Invalid or empty List ID. Please configure in property pane."
      );
      return [];
    }
    const _items: IQuickLinkItem[] = [];
    const getItems = await this._sp.web.lists
      .getById(listID)
      .items.orderBy("Order0")
      .expand("AttachmentFiles", "TargetAudience")
      .select(
        "Title,Link,TargetWindow,Order0,Id,FileDirRef,AttachmentFiles/ServerRelativeUrl,AttachmentFiles/FileName,TargetAudience/Title,TargetAudience/Id"
      )
      .top(itemsDisplay ?? 5)();
    for (let i = 0; i < getItems.length; i++) {
      const item = getItems[i];
      const lst: IQuickLinkItem = {
        Title: item.Title,
        URL: item.Link,
        Icon: item.AttachmentFiles,
        TargetWindow: item.TargetWindow,
        Order: item.Order0,
        Id: item.Id,
        FileDirRef: item.FileDirRef,
        AttachmentFiles: item.AttachmentFiles,
        TargetAudience: item.TargetAudience,
      };

      _items.push(lst);
    }
    return _items;
  }
  public async isMember(groupID: string, userMail: string): Promise<boolean> {
    try {
      // Extract the actual groupId
      const groupId = groupID.split("|")[2];

      // Get users of the current group by Id
      const graphClient =
        await this._webPartContext.msGraphClientFactory.getClient("3");
      const members = await graphClient
        .api(`/groups/${groupId}/members`)
        .version("v1.0")
        .get();

      const users = members.value || [];
      const filteredMembers = users.filter(
        (member: { mail: string }) => member.mail === userMail
      );

      return filteredMembers.length > 0;
    } catch (error) {
      console.error("Error checking group membership:", error);
      if (error.code === "Authorization_RequestDenied") {
        const confirmMessage =
          "Please grant Group.Read.All API permissions to view the web part. Click OK to follow the steps";
        if (window.confirm(confirmMessage)) {
          window.open(
            "https://www.sharepointdesigns.com/blog/how-to-grant-api-permissions-in-sharepoint-admin",
            "_blank"
          );
        }
      }

      return false; // Default to false in case of an error
    }
  }
}
