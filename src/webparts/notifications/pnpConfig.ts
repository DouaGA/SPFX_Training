import { spfi, SPFI, SPFx } from "@pnp/sp";
import { LogLevel, PnPLogging } from "@pnp/logging";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import type { ISPFXContext } from "@pnp/sp";

let _sp: SPFI;

export const getSP = (context?: ISPFXContext): SPFI => {
  if (context) {
    // Initialisation avec le contexte SPFx
    _sp = spfi().using(SPFx(context)).using(PnPLogging(LogLevel.Warning));
    console.log("PnP initialisé avec contexte", context);
  } else if (!_sp) {
    // Fallback sans contexte
    _sp = spfi().using(PnPLogging(LogLevel.Warning));
    console.log("PnP initialisé sans contexte");
  }
  return _sp;
};