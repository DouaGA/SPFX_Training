import { spfi, SPFI, SPFx } from "@pnp/sp";
import { LogLevel, PnPLogging } from "@pnp/logging";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import type { ISPFXContext } from "@pnp/sp";

let _sp: SPFI;

export const getSP = (context?: ISPFXContext): SPFI => {
  if (!_sp) {
    if (context) {
      _sp = spfi().using(SPFx(context)).using(PnPLogging(LogLevel.Warning));
    } else {
      _sp = spfi().using(PnPLogging(LogLevel.Warning));
    }
  }
  return _sp;
};