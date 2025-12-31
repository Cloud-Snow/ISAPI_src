using System;
using System.Globalization;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

public class SPFollowPromotedActionButton : SPPromotedActionButton
{
	private const int MySitePersonalSiteWebTemplateID = 21;

	private const int MySiteHostWebTemplateID = 54;

	private const string FollowSiteQuery = "FollowSite";

	private const string SiteNameQuery = "SiteName";

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (SPContext.Current != null && SPContext.Current.Site != null && SPContext.Current.Site.WebApplication != null && SPContext.Current.Site.WebApplication.Farm != null && (!SPContext.Current.Site.WebApplication.Farm.UserLicensingEnabled || !SPContext.Current.Site.WebApplication.IsUserLicensedForEntity("PersonalSiteRestriction")))
		{
			string originalUrl = string.Format(CultureInfo.InvariantCulture, "/{0}/images/{1}", new object[2]
			{
				SPUtility.ContextLayoutsFolder,
				"spcommon.png"
			});
			string text = StringResourceManager.GetString(LocStringId.ContentFollowing_SiteFollowButton_Text);
			string toolTip = StringResourceManager.GetString(LocStringId.ContentFollowing_SiteFollowButton_Tooltip);
			ClientIDMode = ClientIDMode.Static;
			ID = "site_follow_button";
			ThemeKey = "spcommon";
			ImageUrl = SPUtility.GetThemedImageUrl(originalUrl, "spcommon");
			OffsetX = 218;
			OffsetY = 48;
			HoverOffsetX = 217;
			HoverOffsetY = 192;
			Width = 16;
			Height = 16;
			Text = text;
			AlternateText = text;
			ToolTip = toolTip;
			OnClientClick = "SP.SOD.executeFunc('followingcommon.js', 'FollowSite', function() { FollowSite(); }); return false;";
			if ((!ServerApplication.IsSPO || VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.WexUserProfileO15PortBugFix)) && !SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.ViewPages))
			{
				Visible = false;
			}
			int webTemplateId = SPContext.Current.Web.WebTemplateId;
			if (webTemplateId == 21 || webTemplateId == 54 || SPContext.Current.Web.Features[Guid.Parse("25C934E9-FAF5-49FD-9BB5-4EEB1571EF64")] != null)
			{
				Visible = false;
			}
			Page.Items[typeof(SPFollowPromotedActionButton)] = this;
			string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "SiteName");
			if (SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "FollowSite") != null && value != null)
			{
				string text2 = value;
				string script = "SP.SOD.executeFunc('followingcommon.js', 'FollowSiteFromEmail', function() { FollowSiteFromEmail('" + text2 + "'); });";
				SPPageContentManager.RegisterStartupScript(Page, GetType(), "_SHOWFOLLOWDIALOG_", script);
			}
		}
	}

	public static SPFollowPromotedActionButton GetCurrent(Page page)
	{
		if (page == null)
		{
			return null;
		}
		return page.Items[typeof(SPFollowPromotedActionButton)] as SPFollowPromotedActionButton;
	}
}
