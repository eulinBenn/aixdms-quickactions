import { WebPartContext } from "@microsoft/sp-webpart-base";

// import pnp, pnp logging system, and any other selective imports needed
import { spfi, SPFI, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/batching";
import "@pnp/sp/files";
import "@pnp/sp/site-groups/web";
import "@pnp/sp/site-users/web";
import "@pnp/sp/files/web";
import "@pnp/sp/folders";
import "@pnp/sp/lists/web";
import "@pnp/sp/fields/list";
import "@pnp/sp/items/list";

let _sp: SPFI = new SPFI();

export const getSP = (context?: WebPartContext): SPFI => {
  if (context !== null && context !== undefined) {
    _sp = spfi().using(SPFx(context));
  }
  return _sp;
};
