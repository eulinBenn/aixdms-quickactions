import { WebPartContext } from "@microsoft/sp-webpart-base";
import { DisplayMode } from "@microsoft/sp-core-library";

import { IQuicklinksAttributes } from "../../../shared/models/IObject";
import { IServiceProvider } from "../../../shared/services/IServiceProvider";

export interface IQuicklinksProps {
  attributes:IQuicklinksAttributes;
  provider: IServiceProvider;
  context: WebPartContext;
  displayMode: DisplayMode;
}