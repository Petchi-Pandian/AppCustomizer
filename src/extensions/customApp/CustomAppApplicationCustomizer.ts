import { override } from '@microsoft/decorators';
import {
  BaseApplicationCustomizer,
  PlaceholderContent,
  PlaceholderName
} from '@microsoft/sp-application-base';

import { ISiteConfig } from '../Common/Types';
import { getSiteConfig } from '../Service/SPService';

export interface ICustomAppApplicationCustomizerProperties {
  testMessage: string;
}

export default class CustomAppApplicationCustomizer
  extends BaseApplicationCustomizer<ICustomAppApplicationCustomizerProperties> {

  // ✅ Class properties to store fetched data
  private _siteConfig: ISiteConfig | null = null;
  private _topPlaceholder: PlaceholderContent | undefined;

  @override
  public async onInit(): Promise<void> {

    // ✅ Step 1: Fetch SiteConfig from SharePoint list
    this._siteConfig = await getSiteConfig(this.context);

    // ✅ Step 2: If IsActive = false or no item found → skip banner entirely
    if (!this._siteConfig) {
      console.log("SiteConfig: No active banner found. Skipping placeholder.");
      return;
    }

    console.log("SiteConfig loaded:", this._siteConfig);

    // ✅ Step 3: Render banner only if active
    this._renderBanner();

    return Promise.resolve();
  }

  private _renderBanner(): void {

    // ✅ Get top placeholder
    if (!this._topPlaceholder) {
      this._topPlaceholder = this.context.placeholderProvider.tryCreateContent(
        PlaceholderName.Top,
        { onDispose: this._onDispose }
      );
    }

    // ✅ If placeholder not available, exit
    if (!this._topPlaceholder) {
      console.error("Top placeholder not found.");
      return;
    }

    // ✅ If siteConfig exists, inject banner HTML
    if (this._siteConfig && this._topPlaceholder.domElement) {
      this._topPlaceholder.domElement.innerHTML = `
        <div style="
          background-color: ${this._siteConfig.BgColor};
          color: #ffffff;
          padding: 10px 20px;
          text-align: center;
          font-size: 14px;
          font-weight: bold;
          width: 100%;
          box-sizing: border-box;
        ">
          📢 ${this._siteConfig.Message}
        </div>
      `;
    }
  }

  private _onDispose(): void {
    console.log("Banner disposed.");
  }
}