import { IPropertyFieldGroupOrPerson } from "@pnp/spfx-property-controls/lib/PropertyFieldPeoplePicker";

interface ISPImage {
  FileName: string;
  originalFileName: string;
}

interface ISPAttachment {
  FileName?: string;
  ServerRelativeUrl: string;
}

interface ISPURL {
  Url: string;
  Description: string;
}
export interface ICustomCSSProperties {
  shiftLogo: boolean;
  hideTenantLogo: boolean;
  fullWidth: boolean;
  spacing: number;
  alignment: string;
}
export interface IQuickLinkItem {
  QLinks?: string;
  Title?: string;
  Id: string;
  URL: ISPURL;
  Icon?: ISPImage;
  TargetWindow?: string;
  Order?: number;
  IconHover?: ISPImage;
  FileDirRef?: string;
  AttachmentFiles?: ISPAttachment[];
  TargetAudience: string;
}
export interface IQuickLinkCollectionItem {
  Hide: boolean;
  Iconfile: string;
  sortOrder: number;
  target: string;
  title: string;
  url: string;
  peopleWrapper: string;
}
export interface IQuickLink {
  Id: number;
  Title: string;
  URL: string;
  AttachmentFiles?: ISPAttachment;
  Icon: ISPImage;
  FileDirRef?: string;
  IconHover?: ISPImage;
}

interface IWebpartHeader {
  title: string;
  showWebpartTitle: boolean;
  showAdmin: boolean;
  webPartAdmin: IPropertyFieldGroupOrPerson[];
  headingLevel: string;
}
interface ILayoutSettings {
  selectedLayout: string;
  alignment: string;
  enableBorder: boolean;
  enableBoxshadow: boolean;
  itemsDisplay: number;
}
interface IConfigSettings {
  dataSource: string;
  listID: string;
  listName: string;
  collectionData: IQuickLinkCollectionItem[];
}
interface IAppearanceSettings {
  selectedColors?: {
    themePrimary: string | undefined;
    backgroundColor: string | undefined;
  };
  selectedColorstxt?: {
    themePrimary: string | undefined;
  };
}
export interface IQuicklinksAttributes {
  webPartHeader: IWebpartHeader;
  layout: ILayoutSettings;
  config: IConfigSettings;
  appearance: IAppearanceSettings;
}