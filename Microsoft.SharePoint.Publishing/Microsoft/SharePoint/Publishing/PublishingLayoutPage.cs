using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.Mobile;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Base class for all publishing layout pages. </summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class PublishingLayoutPage : PublishingCachablePage
{
	/// <summary>Initializes the master page that should be used for the current request.</summary>
	/// <param name="e">Event argument.</param>
	protected override void OnPreInit(EventArgs e)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("PublishingTemplateRedirectionPage", TaggingUtilities.ReserveTag(7222662u), TaggingUtilities.ReserveTag(7222663u), TaggingUtilities.ReserveTag(7222664u));
		base.OnPreInit(e);
		SPContext current = SPContext.Current;
		if (current == null)
		{
			SPException ex = new SPException(Resources.GetString("ErrorInvalidSPContextCurrent"));
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7222665u), ex);
			ULS.SendTraceTag(930046515u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "PublishingLayoutPage.OnPreInit(): Exception: SPContext.Current is null");
			throw ex;
		}
		UpdateHttpContextHandler();
		string text = HttpContext.Current.Request.QueryString["OverrideMasterPageUrl"];
		if (text == null)
		{
			using (new SPMonitoredScope("PublishingMobile: Set Master Page", 100u, new SPSqlQueryCounter(0)))
			{
				SPWeb web = current.Web;
				try
				{
					if (Microsoft.SharePoint.Publishing.Mobile.Utilities.IsPublishingMobileFeatureEnabled(current.Site))
					{
						string effectiveMobileChannelSafelyToSetMasterPage = DeviceChannel.GetEffectiveMobileChannelSafelyToSetMasterPage();
						if (!Microsoft.SharePoint.Publishing.Mobile.Utilities.IsDefaultChannel(effectiveMobileChannelSafelyToSetMasterPage))
						{
							ICacheManager managerForContextSite = CacheManagerFactory.GetManagerForContextSite();
							Dictionary<string, CachedMappingTargetMasterPage> masterPageMapping = managerForContextSite.MobileCache.GetMasterPageMapping(web);
							CachedMappingTargetMasterPage value = null;
							if (masterPageMapping != null && masterPageMapping.TryGetValue(effectiveMobileChannelSafelyToSetMasterPage, out value) && !string.IsNullOrEmpty(value.MasterPageUrl))
							{
								SPUserEngagement.WriteLog("DeviceChannels_TemplateRedirectionPage");
								text = value.MasterPageUrl;
							}
						}
					}
				}
				catch (Exception ex2)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7222666u), ex2);
					ULS.SendExceptionTag(1857159u, ULSCat.msoulscat_CMS_Publishing, ex2);
				}
				if (text == null)
				{
					text = AssignMasterPageOfDefaultChannel(web);
				}
			}
		}
		HttpContext.Current.Items["MasterPageUrl"] = text;
		MasterPageFile = text;
		string text2 = HttpContext.Current.Request.QueryString["InDesignPreview"];
		if (text2 != null)
		{
			current.SetDesignTimeOnContext();
		}
		sPReliabilityMonitor.Success();
	}

	internal void UpdateHttpContextHandler()
	{
		if (Page != null && HttpContext.Current != null)
		{
			HttpContext.Current.Handler = Page;
		}
	}

	private static string AssignMasterPageOfDefaultChannel(SPWeb web)
	{
		string masterPageOverride = SPUtility.GetMasterPageOverride(HttpContext.Current);
		if (string.IsNullOrEmpty(masterPageOverride))
		{
			return web.CustomMasterUrl;
		}
		return masterPageOverride;
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null && HttpContext.Current.User.Identity.IsAuthenticated && PublishingWeb.IsPublishingWeb(SPContext.Current.Web))
		{
			Page.Controls.Add(new PublishingPageStateControl());
			current.CommandUIVisible = true;
			current.MakeTabAvailable("Ribbon.Read", "WSSPageStateVisibilityContext");
			current.MakeTabAvailable("Ribbon.WikiPageTab", "WSSPageStateVisibilityContext");
			current.MakeTabAvailable("Ribbon.PublishTab", "WSSPageStateVisibilityContext");
			current.EnableVisibilityContext("WSSPageStateVisibilityContext");
			current.TrimById("Ribbon.WebPartPage", "WSSWebPartPage");
			current.TrimById("Ribbon.WikiPageTab.Manage.RenamePage", "WSSPageStateVisibilityContext");
			current.TrimById("Ribbon.EditingTools.CPEditTab.Layout.PageLayout", "WSSPageStateVisibilityContext");
		}
		if (ConsoleVisibleUtilities.InPreviewMode && (ConsoleUtilities.ContextualListItemCached == null || !ConsoleUtilities.ContextualListItemCached.IsPublishingPage))
		{
			SiteActions current2 = SiteActions.GetCurrent(Page);
			if (current2 != null)
			{
				current2.Visible = false;
			}
			current.TrimById("Ribbon.Read");
			current.DisableVisibilityContext("WSSPageStateVisibilityContext");
		}
	}

	/// <summary>Creates a <see cref="T:Microsoft.SharePoint.Publishing.PublishingLayoutPage" /> object.</summary>
	public PublishingLayoutPage()
	{
	}
}
