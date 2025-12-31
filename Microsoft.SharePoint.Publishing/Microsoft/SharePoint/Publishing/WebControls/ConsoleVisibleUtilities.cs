using System;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

internal static class ConsoleVisibleUtilities
{
	internal const string ConsoleOn = "true";

	internal const string ConsoleOff = "false";

	internal const string PreviewModeOn = "true";

	internal const string PreviewModeName = "PagePreview";

	internal const string CookieNamePrefix = "ConsoleVisible";

	internal const string DefaultVisiblity = "DefaultConsoleVisibility";

	internal static string CookieName => "ConsoleVisible" + ConsoleUtilities.ContextualSite.ID.ToString();

	internal static bool InPreviewMode => HttpContext.Current.Request.QueryString.Get("PagePreview") == "true";

	internal static bool ForceShowStatusBar
	{
		get
		{
			if (ConsoleUtilities.ContextualListItemCached is ICachedPage cp)
			{
				return ConsoleUtilities.IsNewVariationSourceAvailable(cp);
			}
			return false;
		}
	}

	public static bool CanShowSiteActionsMenuItems
	{
		get
		{
			SPBasePermissions sPBasePermissions = SPBasePermissions.ViewListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewVersions | SPBasePermissions.ViewFormPages | SPBasePermissions.Open | SPBasePermissions.ViewPages | SPBasePermissions.CreateSSCSite | SPBasePermissions.BrowseUserInfo | SPBasePermissions.UseClientIntegration | SPBasePermissions.UseRemoteAPIs | SPBasePermissions.CreateAlerts;
			CombinedBasePermissions combinedBasePermissions = new CombinedBasePermissions();
			if ((sPBasePermissions | combinedBasePermissions.ListItemPermissions) == sPBasePermissions && (sPBasePermissions | combinedBasePermissions.ListPermissions) == sPBasePermissions && (sPBasePermissions | combinedBasePermissions.RootSitePermissions) == sPBasePermissions)
			{
				return (sPBasePermissions | combinedBasePermissions.SitePermissions) != sPBasePermissions;
			}
			return true;
		}
	}

	public static bool CurrentCachedPageIsPublishedVersion()
	{
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached == null)
		{
			return false;
		}
		return contextualListItemCached.Level == SPFileLevel.Published;
	}

	public static bool CanConsoleCurrentlyBeVisible()
	{
		bool inPreviewMode = InPreviewMode;
		SPWeb contextualWeb = ConsoleUtilities.ContextualWeb;
		SPList contextualList = ConsoleUtilities.ContextualList;
		if (contextualWeb == null)
		{
			string output = "Context SPWeb is null!  Hiding Console.";
			ULS.SendTraceTag(913274160u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, output);
			return false;
		}
		bool flag = false;
		if (contextualList != null)
		{
			flag = contextualList.DoesUserHavePermissions(SPBasePermissions.EditListItems);
		}
		if (contextualWeb.DoesUserHavePermissions(SPBasePermissions.EditListItems) || flag)
		{
			return !inPreviewMode;
		}
		return false;
	}

	public static void ToggleConsoleOn()
	{
		HttpContext current = HttpContext.Current;
		current.Response.Cookies.Add(new HttpCookie(CookieName, "true"));
		current.Response.Cookies[CookieName].Expires = DateTime.Now.AddYears(1);
		current.Items[CookieName] = "true";
	}

	public static void ToggleConsoleOff()
	{
		HttpContext current = HttpContext.Current;
		current.Response.Cookies.Add(new HttpCookie(CookieName, "false"));
		current.Response.Cookies[CookieName].Expires = DateTime.Now.AddYears(1);
		current.Items[CookieName] = "false";
	}

	internal static bool ConsoleAppliesInCurrentContext()
	{
		if (!ConsoleUtilities.IsDocLibListItem() && !ConsoleUtilities.IsNewListItem())
		{
			return false;
		}
		if (ConsoleUtilities.IsMasterPageGalleryUrlForSite())
		{
			return false;
		}
		SPContext current = SPContext.Current;
		if (current == null || current.Web.Features[FeatureIds.Publishing] == null)
		{
			return false;
		}
		return true;
	}

	public static bool GetConsoleFullyVisible()
	{
		if (!ConsoleAppliesInCurrentContext())
		{
			return false;
		}
		SPControlMode formContextMode = ConsoleUtilities.FormContextMode;
		if (formContextMode == SPControlMode.Edit)
		{
			return true;
		}
		if (SPContext.Current.FileLevel != SPFileLevel.Published)
		{
			return true;
		}
		HttpContext current = HttpContext.Current;
		if (current.Items[CookieName] != null)
		{
			return current.Items[CookieName].ToString() == "true";
		}
		return GetConsoleVisibleCookieValue();
	}

	public static bool GetConsoleVisibleCookieValue()
	{
		return GetConsoleVisibleCookieValue(ConsoleUtilities.ContextualSite.ID);
	}

	public static bool GetConsoleVisibleCookieValue(Guid siteId)
	{
		HttpContext current = HttpContext.Current;
		bool result = false;
		if (current.Items["DefaultConsoleVisibility"] != null)
		{
			result = current.Items["DefaultConsoleVisibility"].ToString() == "true";
		}
		HttpCookie httpCookie = current.Request.Cookies["ConsoleVisible" + siteId.ToString()];
		if (httpCookie != null)
		{
			if (httpCookie.Value == "true")
			{
				result = CanShowSiteActionsMenuItems;
			}
			else if (httpCookie.Value == "false")
			{
				result = false;
			}
		}
		return result;
	}

	internal static bool IsRibbonAlwaysShownByDefault(SPWeb web)
	{
		bool result = true;
		if (web != null)
		{
			ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
			ICachedArea cachedArea = managerForContextSite.ObjectFactory.CreateWebFromUrl(web.ServerRelativeUrl);
			if (cachedArea != null)
			{
				result = !CommonUtilities.GetBooleanProperty(cachedArea.Properties, "__DisplayShowHideRibbonActionId", defaultValue: true);
			}
		}
		return result;
	}
}
