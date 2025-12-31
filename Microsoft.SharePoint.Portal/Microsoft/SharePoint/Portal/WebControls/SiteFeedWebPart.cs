using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SiteFeedWebPart : FeedWebPartBase
{
	protected override void OnInit(object sender, EventArgs e)
	{
		base.OnInit(sender, e);
		base.ShowPostBox = false;
		base.DisplayName = SPContext.Current.Web.Title;
		if (base.DisplayName == null || base.DisplayName.Length == 0)
		{
			base.DisplayName = SPContext.Current.Web.Name;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(object sender, EventArgs e)
	{
		if (!UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current) || (SPContext.Current.Web.AnonymousState == SPWeb.WebAnonymousState.On && SPContext.Current.Web.CurrentUser == null))
		{
			Visible = false;
			return;
		}
		if (base.WebPartManager == null || base.WebPartManager.DisplayMode == WebPartManager.BrowseDisplayMode)
		{
			RegisterScripts();
			bool isSiteFeed = true;
			base.ShowPostBox = true;
			string url = SPContext.Current.Web.Url;
			SetUpInitialData(isSiteFeed, url);
			if (DeltaPage.IsRenderingDelta(Page))
			{
				RegisterStartupScriptForPersistentFeed(isSiteFeed: true, url);
			}
		}
		OnPreRender(e);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void RenderWebPart(HtmlTextWriter writer)
	{
		if (!UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
		{
			return;
		}
		if (base.WebPartManager == null || base.WebPartManager.DisplayMode == WebPartManager.BrowseDisplayMode)
		{
			bool isSiteFeed = true;
			WriteInitialDataToPage(writer);
			if (!DeltaPage.IsRenderingDelta(Page))
			{
				RegisterStartupScriptForPersistentFeed(isSiteFeed, SPContext.Current.Web.Url);
			}
		}
		base.RenderWebPart(writer);
	}
}
