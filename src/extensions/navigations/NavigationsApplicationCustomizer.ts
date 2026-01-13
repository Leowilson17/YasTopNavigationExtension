import * as React from "react";
import * as ReactDOM from "react-dom";
import { Log } from "@microsoft/sp-core-library";
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName,
} from "@microsoft/sp-application-base";
import { Dialog } from "@microsoft/sp-dialog";

import * as strings from "NavigationsApplicationCustomizerStrings";
import TopNavigation from "./TopNavigation/TopNavigation";
import { sp } from "@pnp/sp/presets/all";

const LOG_SOURCE: string = "NavigationsApplicationCustomizer";

/**
 * If your command set uses the ClientSideComponentProperties JSON input,
 * it will be deserialized into the BaseExtension.properties object.
 * You can define an interface to describe it.
 */
export interface INavigationsApplicationCustomizerProperties {
  // This is an example; replace with your own property
  testMessage: string;
}

/** A Custom Action which can be run during execution of a Client Side Application */
export default class NavigationsApplicationCustomizer extends BaseApplicationCustomizer<INavigationsApplicationCustomizerProperties> {
  private _topPlaceholder: PlaceholderContent | undefined;

  public async onInit(): Promise<void> {
    await sp.setup({
      spfxContext: this.context,
    });
    let message: string = this.properties.testMessage;
    if (!message) {
      message = "(No properties were provided.)";
    }

    if (!this._topPlaceholder) {
      this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top
      );

      if (!this._topPlaceholder) {
        console.error("The expected placeholder (Top) was not found.");
        return;
      }

      const elem: React.ReactElement<any> = React.createElement(TopNavigation, {
        context: this.context,
      });
      ReactDOM.render(elem, this._topPlaceholder.domElement);
    }

    return Promise.resolve();
  }
}
