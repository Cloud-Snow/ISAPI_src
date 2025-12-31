using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;

namespace Microsoft.Office.Server.Search.Administration;

internal static class SearchTemplatesRenditionsUtility
{
	internal static ImageRendition OldVideoImageRendtion = new ImageRendition
	{
		Name = GetImageRenditionName(Microsoft.Office.Server.Search.LocStringId.ImageRenditionTitle_Video),
		Width = 101,
		Height = 57
	};

	internal static ImageRendition NewVideoImageRendtion = new ImageRendition
	{
		Name = GetImageRenditionName(Microsoft.Office.Server.Search.LocStringId.ImageRenditionTitle_Video),
		Width = 120,
		Height = 68
	};

	internal static readonly ImageRendition[] ImageRenditions = new ImageRendition[4]
	{
		new ImageRendition
		{
			Name = GetImageRenditionName(Microsoft.Office.Server.Search.LocStringId.ImageRenditionTitle_Picture3Lines),
			Width = 100,
			Height = 100
		},
		new ImageRendition
		{
			Name = GetImageRenditionName(Microsoft.Office.Server.Search.LocStringId.ImageRenditionTitle_PictureOnTop),
			Width = 304,
			Height = 100
		},
		new ImageRendition
		{
			Name = GetImageRenditionName(Microsoft.Office.Server.Search.LocStringId.ImageRenditionTitle_LargePicture),
			Width = 468,
			Height = 220
		},
		NewVideoImageRendtion
	};

	private static string GetImageRenditionName(Microsoft.Office.Server.Search.LocStringId renditionNameId)
	{
		return string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImageRenditionTitle_Format), new object[1] { Microsoft.Office.Server.Search.StringResourceManager.GetString(renditionNameId) });
	}

	internal static void ProvisionImageRenditions(SPSite site, bool remove)
	{
		string text = (remove ? "removing" : "provisioning");
		ULS.SendTraceTag(1951872u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchTemplatesRenditionsUtility.ProvisionImageRenditions start {0} renditions for site at {1}", text, site.Url);
		ImageRenditionCollection renditions = SiteImageRenditions.GetRenditions(site);
		bool flag = false;
		ImageRendition[] imageRenditions = ImageRenditions;
		foreach (ImageRendition rendition in imageRenditions)
		{
			flag |= EnsureRenditionProvisioned(renditions, rendition, remove);
		}
		if (flag)
		{
			renditions.Update();
			ULS.SendTraceTag(1951873u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchTemplatesRenditionsUtility.ProvisionImageRenditions updated renditions for site at {0}", site.Url);
		}
		else
		{
			ULS.SendTraceTag(1951874u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchTemplatesRenditionsUtility.ProvisionImageRenditions no need to update renditions for site at {0}", site.Url);
		}
		ULS.SendTraceTag(1951875u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchTemplatesRenditionsUtility.ProvisionImageRenditions end {0} renditions for site at {1}", text, site.Url);
	}

	internal static void UpdateImageRenditionForVideo(SPSite site)
	{
		UpdateImageRendition(site, OldVideoImageRendtion, NewVideoImageRendtion);
	}

	private static void UpdateImageRendition(SPSite site, ImageRendition oldRendition, ImageRendition newRendition)
	{
		ULS.SendTraceTag(2389401u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchTemplatesRenditionsUtility.UpdateRendition start updating the rendition '{0}' for site at {1}", oldRendition.Name, site.Url);
		ImageRenditionCollection renditions = SiteImageRenditions.GetRenditions(site);
		bool flag = false;
		ImageRendition renditionByNameAndDimensions = renditions.GetRenditionByNameAndDimensions(oldRendition.Name, oldRendition.Width, oldRendition.Height);
		if (renditionByNameAndDimensions != null)
		{
			renditions.Remove(renditionByNameAndDimensions);
			flag = true;
		}
		if (flag | EnsureRenditionProvisioned(renditions, newRendition, remove: false))
		{
			renditions.Update();
			ULS.SendTraceTag(2389402u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchTemplatesRenditionsUtility.UpdateRendition updated rendition '{0}' for site at {1}", newRendition.Name, site.Url);
		}
		else
		{
			ULS.SendTraceTag(2389403u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchTemplatesRenditionsUtility.UpdateRendition no need to update rendition '{0}' for site at {1}", newRendition.Name, site.Url);
		}
		ULS.SendTraceTag(2389404u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchTemplatesRenditionsUtility.UpdateRendition end updating the rendition '{0}' for site at {1}", oldRendition.Name, site.Url);
	}

	private static bool EnsureRenditionProvisioned(ImageRenditionCollection renditions, ImageRendition rendition, bool remove)
	{
		ImageRendition renditionByNameAndDimensions = renditions.GetRenditionByNameAndDimensions(rendition.Name, rendition.Width, rendition.Height);
		if ((remove && renditionByNameAndDimensions == null) || (!remove && renditionByNameAndDimensions != null))
		{
			return false;
		}
		if (remove)
		{
			renditions.Remove(renditionByNameAndDimensions);
		}
		else
		{
			renditions.Add(rendition);
		}
		ULS.SendTraceTag(1951876u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchTemplatesRenditionsUtility.EnsureRenditionProvisioned {0} rendition {1} with width={2} and height={3}", remove ? "removed" : "added", rendition.Name, rendition.Width, rendition.Height);
		return true;
	}
}
