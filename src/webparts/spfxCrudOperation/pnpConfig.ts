import { spfi, SPFI } from "@pnp/sp";
import { LogLevel, PnPLogging } from "@pnp/logging";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/fields";
import "@pnp/sp/sputilities";
import { SPFx } from "@pnp/sp";
import type { ISPFXContext } from "@pnp/sp";

let _sp: SPFI;

declare global {
  interface Window {
    SPFX_DEBUG: boolean;
  }
}

// Setup PnP Logging
export const getsp = (context?: ISPFXContext): SPFI => {
  if (!_sp) {
    if (context) {
      _sp = spfi().using(SPFx(context)).using(PnPLogging(LogLevel.Warning));
    } else {
      _sp = spfi().using(PnPLogging(LogLevel.Warning));
    }
  }
  return _sp;
};

// Helper to get sp with context (alternative method)
export const getSP = (context?: ISPFXContext): SPFI => {
  if (!_sp && context) {
    _sp = spfi().using(SPFx(context)).using(PnPLogging(LogLevel.Warning));
  } else if (!_sp) {
    _sp = spfi().using(PnPLogging(LogLevel.Warning));
  }
  return _sp;
};