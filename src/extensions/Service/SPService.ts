import { ApplicationCustomizerContext } from "@microsoft/sp-application-base";
import { ISiteConfig } from "../Common/Types";

export const getSiteConfig = async (
  context: ApplicationCustomizerContext
): Promise<ISiteConfig | null> => {
  try {
    const siteUrl = context.pageContext.web.absoluteUrl;

    const params = new URLSearchParams();
    params.append("$select", "Title,Message,IsActive,BgColor");
    params.append("$filter", "IsActive eq 1");  // ✅ only fetch active items
    params.append("$top", "1");                 // ✅ get first active item

    const url = `${siteUrl}/_api/web/lists/getbytitle('SiteConfig')/items?${params.toString()}`;

    const response = await fetch(url, {
      headers: {
        Accept: "application/json;odata=nometadata"
      }
    });

    const data = await response.json();

    // ✅ If no active item found, return null
    if (!data.value || data.value.length === 0) {
      return null;
    }

    return data.value[0] as ISiteConfig;

  } catch (error) {
    console.error("Error fetching SiteConfig:", error);
    return null;
  }
};