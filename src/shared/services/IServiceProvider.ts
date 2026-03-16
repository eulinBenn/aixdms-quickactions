import { IQuickLinkItem } from "../models/IObject";

export interface IServiceProvider {
  //Lists
  getFileContent(filePath: string): Promise<string>;
  getQuickLinkListItems(
    listID: string,
    itemsDisplay: number
  ): Promise<IQuickLinkItem[]>;
  getListName(listID: string, siteURL?: string): Promise<string>;
  getCurrentUserGroups(): Promise<number[]>;
  getCurrentUserId(): Promise<number>;
  getCurrentUserEmailID(): Promise<string>;
  isMember(groupName: string, userID: string): Promise<boolean>;
}
