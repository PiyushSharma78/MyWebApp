import * as React from "react";
import * as ReactDOM from "react-dom";
import { BaseFormCustomizer } from "@microsoft/sp-listview-extensibility";
import MyFormCustomizer, {
  IMyFormCustomizerProps,
} from "./components/MyFormCustomizer";
import { SPHttpClient, SPHttpClientResponse } from "@microsoft/sp-http";

export default class MyFormCustomizerFormCustomizer extends BaseFormCustomizer<any> {
  public render(): void {
    const element: React.ReactElement<IMyFormCustomizerProps> =
      React.createElement(MyFormCustomizer, {
        context: this.context,
        displayMode: this.displayMode,
        onClose: this._onClose,
        onSubmit: this._submitData,
      } as IMyFormCustomizerProps);

    ReactDOM.render(element, this.domElement);
  }

  private _submitData = async (data: {
    Title: string;
    Color: string;
    ModelNo: string;
    ModelYear: string;
  }): Promise<void> => {
    try {
      const listName = "DemoList"; // Make sure list exists
      const siteUrl = this.context.pageContext.web.absoluteUrl;

      const body = {
        Title: data.Title,
        Color: data.Color,
        ModelNo_x002e_: data.ModelNo, // Use internal name if needed
        ModelYear: data.ModelYear,
      };

      console.log("Saving to DemoList:", body);

      const response: SPHttpClientResponse =
        await this.context.spHttpClient.post(
          `${siteUrl}/_api/web/lists/getbytitle('${listName}')/items`,
          SPHttpClient.configurations.v1,
          {
            headers: {
              Accept: "application/json;odata.metadata=none",
              "Content-Type": "application/json;odata=nometadata",
            },
            body: JSON.stringify(body),
          }
        );

      const text = await response.text();
      console.log("Response status:", response.status);
      console.log("Response text:", text);

      if (!response.ok) {
        throw new Error(`Error ${response.status}: ${text}`);
      }

      console.log("Item saved successfully!");
      // ❌ Do NOT call this.formSaved() → stays on same page
    } catch (error) {
      console.error(error);
      throw error; // Will be caught in MyFormCustomizer.tsx
    }
  };

  private _onClose = (): void => {
    this.formClosed(); // Close only when user clicks "Close"
  };

  public onDispose(): void {
    ReactDOM.unmountComponentAtNode(this.domElement);
    super.onDispose();
  }
}
