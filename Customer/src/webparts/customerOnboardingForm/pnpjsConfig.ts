import { spfi, SPFI } from '@pnp/sp';
import { SPFx } from '@pnp/sp/behaviors/spfx';
import '@pnp/sp/webs';
import '@pnp/sp/lists';
import '@pnp/sp/items';
import { WebPartContext } from '@microsoft/sp-webpart-base';

// Single cached SPFI instance for the whole web part / app.
// Call getSP(this.context) once (e.g. in onInit / componentDidMount) and
// getSP() (no args) anywhere else it's already been initialized.
let _sp: SPFI | undefined = undefined;

export const getSP = (context?: WebPartContext): SPFI => {
  if (_sp === undefined && context !== undefined) {
    _sp = spfi().using(SPFx(context));
  }
  return _sp as SPFI;
};
