using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls.WebParts;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class PublishedFeedWebPart : FeedWebPartBase
{
	internal bool HideWebPartOnError { get; set; }

	protected override void OnInit(object sender, EventArgs e)
	{
		base.OnInit(sender, e);
		base.ShowPostBox = false;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(object sender, EventArgs e)
	{
		if (!UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
		{
			Visible = false;
			return;
		}
		base.DisplayName = ((base.OwnerProfile != null) ? base.OwnerProfile.DisplayName : "");
		if (base.WebPartManager == null || base.WebPartManager.DisplayMode == WebPartManager.BrowseDisplayMode)
		{
			if (base.CurrentUserProfile != null && base.OwnerProfile != null && StringSupport.StringCompareInvariantCulture(base.CurrentUserProfile.AccountName, base.OwnerProfile.AccountName, ignoreCase: true) != 0 && base.CurrentUserProfile.PersonalSiteCapabilities.HasFlag(PersonalSiteCapabilities.Guest))
			{
				Visible = false;
				return;
			}
			RegisterScripts();
			SetUpInitialData(isSiteFeed: false, "");
			if (DeltaPage.IsRenderingDelta(Page))
			{
				RegisterStartupScriptForPersistentFeed(isSiteFeed: false, "");
			}
		}
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			WebPartTitleTranslator.TranslateTitle(this);
		}
		if (!SocialUtility.CanUseSocialFeatures(SPContext.Current))
		{
			Hidden = true;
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
		if ((base.WebPartManager == null || base.WebPartManager.DisplayMode == WebPartManager.BrowseDisplayMode) && ((base.OwnerProfile != null && base.OwnerProfile.PersonalSiteCapabilities.HasFlag(PersonalSiteCapabilities.Social)) || IsThreadViewPage() || (base.OwnerProfile != null && base.OwnerProfile.AccountName.ToUpperInvariant() == UserProfileGlobal.GetCurrentUserName().ToUpperInvariant() && base.OwnerProfile.CanCreatePersonalSite)) && (base.StatusCode == -1 || base.StatusCode == 0 || !HideWebPartOnError))
		{
			WriteInitialDataToPage(writer);
			if (!DeltaPage.IsRenderingDelta(Page))
			{
				RegisterStartupScriptForPersistentFeed(isSiteFeed: false, "");
			}
		}
		base.RenderWebPart(writer);
	}
}
