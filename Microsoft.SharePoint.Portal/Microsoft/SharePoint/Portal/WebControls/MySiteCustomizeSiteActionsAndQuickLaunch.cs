using System;
using System.Globalization;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

public sealed class MySiteCustomizeSiteActionsAndQuickLaunch : SPControl
{
	private UserProfile Profile { get; set; }

	private UserProfile MyProfile { get; set; }

	private SPWeb PersonalWeb { get; set; }

	private string PersonalSiteUrl { get; set; }

	private bool IsViewListsPage
	{
		get
		{
			if (Page is LayoutsPageBase)
			{
				return "ASP._layouts_15_viewlsts_aspx".Equals(Page.GetType().FullName, StringComparison.Ordinal);
			}
			return false;
		}
	}

	internal bool ShouldRegisterProfileHeaderScript
	{
		get
		{
			if (IsViewListsPage)
			{
				if (Profile != null && !Profile.IsSelf)
				{
					return !SPRequestParameterUtility.TryGetValue<bool>(Page.Request, "MaintainUserChrome");
				}
				return false;
			}
			return false;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (Page is PersonalWebPartPage personalWebPartPage)
		{
			Profile = personalWebPartPage.Profile;
			MyProfile = personalWebPartPage.MyProfile;
			if (Profile != null && MyProfile != null)
			{
				if (Profile.IsSelf)
				{
					PersonalSiteUrl = personalWebPartPage.PersonalSiteUrl;
					PersonalWeb = personalWebPartPage.PersonalWeb;
				}
				else
				{
					SPSite personalSite = MyProfile.GetPersonalSite(GetPersonalSiteOptions.None);
					if (personalSite != null)
					{
						PersonalSiteUrl = MyProfile.MakePersonalSiteUrl();
						PersonalWeb = personalSite.OpenWeb(personalSite.ServerRelativeUrl, SPSiteOpenWebOptions.None);
					}
				}
			}
			else
			{
				ULS.SendTraceTag(4235989u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "User Profile loading error");
			}
		}
		else
		{
			try
			{
				ProfilePropertyLoader profilePropertyLoader;
				if (IsViewListsPage)
				{
					profilePropertyLoader = new ProfilePropertyLoader();
					Controls.Add(profilePropertyLoader);
				}
				else
				{
					profilePropertyLoader = ProfilePropertyLoader.FindLoader(Page);
				}
				if (profilePropertyLoader != null)
				{
					Profile = profilePropertyLoader.ProfileLoaded;
					MyProfile = profilePropertyLoader.ProfileCurrentUser;
				}
				else
				{
					ProfileLoader profileLoader = ProfileLoader.GetProfileLoader();
					if (profileLoader != null)
					{
						profileLoader.LoadFullProfile = true;
						Profile = profileLoader.GetUserProfile();
						MyProfile = Profile;
					}
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(4235990u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "User Profile loading error: {0}.", ex);
			}
			if (Profile != null)
			{
				PersonalSiteUrl = MyProfile.MakePersonalSiteUrl();
				SPSite personalSite2 = MyProfile.GetPersonalSite(GetPersonalSiteOptions.None);
				if (personalSite2 != null)
				{
					try
					{
						using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
						{
							PersonalWeb = personalSite2.OpenWeb(personalSite2.ServerRelativeUrl, SPSiteOpenWebOptions.InitNavigationCache);
						}
					}
					catch (UnauthorizedAccessException)
					{
					}
				}
			}
		}
		if (SPUtility.IsCompatibilityLevel15Up)
		{
			CustomizeSiteActions();
			CustomizeQuickLaunch();
			if (ShouldRegisterProfileHeaderScript)
			{
				PersonalWebPartPage.RegisterProfileHeaderScript(Profile, Page);
			}
		}
	}

	private void CustomizeSiteActions()
	{
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null || PersonalWeb == null)
		{
			return;
		}
		SiteActions current = SiteActions.GetCurrent(Page);
		if (current == null)
		{
			return;
		}
		string text = "?Source=" + SPHttpUtility.UrlKeyValueEncode(SPAlternateUrl.ContextUri.ToString());
		string baseUrlPath = SPUrlUtility.CombineUrl(PersonalSiteUrl, SPUtility.ContextLayoutsFolder);
		int menuGroupId = 200;
		int num = 230;
		foreach (Control control in current.MenuTemplateControl.Controls)
		{
			if (!(control is MenuItemTemplate menuItemTemplate))
			{
				continue;
			}
			if (contextWeb.WebTemplateId == 21)
			{
				if (string.Equals(menuItemTemplate.ID, "MenuItem_EditPage", StringComparison.OrdinalIgnoreCase))
				{
					menuItemTemplate.Visible = false;
				}
				else if (string.Equals(menuItemTemplate.ID, "MenuItem_Create", StringComparison.OrdinalIgnoreCase))
				{
					menuItemTemplate.Visible &= contextWeb.Site.WebApplication.IsUserLicensedForEntity("MySites");
				}
			}
			else if (!SPUtility.IsCompatibilityLevel15Up || !VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DonMTSettingsLinkBlock) || contextWeb.Site.WebApplication.IsUserLicensedForEntity("MySites"))
			{
				if (string.Equals(menuItemTemplate.ID, "MenuItem_Create", StringComparison.OrdinalIgnoreCase))
				{
					menuItemTemplate.ClientOnClickNavigateUrl = SPUrlUtility.CombineUrl(baseUrlPath, "addanapp.aspx") + text;
					menuItemTemplate.Visible = PersonalWeb.DoesUserHavePermissions(menuItemTemplate.Permissions);
					menuItemTemplate.Permissions = SPBasePermissions.ViewPages;
				}
				if (string.Equals(menuItemTemplate.ID, "MenuItem_ViewAllSiteContents", StringComparison.OrdinalIgnoreCase))
				{
					menuItemTemplate.ClientOnClickNavigateUrl = SPUrlUtility.CombineUrl(baseUrlPath, "viewlsts.aspx");
					menuItemTemplate.Visible = PersonalWeb.DoesUserHavePermissions(menuItemTemplate.Permissions);
					menuItemTemplate.Permissions = SPBasePermissions.ViewPages;
				}
				if (string.Equals(menuItemTemplate.ID, "MenuItem_Settings", StringComparison.OrdinalIgnoreCase))
				{
					menuGroupId = menuItemTemplate.MenuGroupId;
					num = menuItemTemplate.Sequence;
				}
			}
		}
		checked
		{
			if (contextWeb.WebTemplateId == 54 && contextWeb.UserIsSiteAdmin)
			{
				string localizedString = SPUtility.GetLocalizedString("$Resources:spscore,ManageSharedAppsDisplayName", null, (uint)CultureInfo.CurrentUICulture.LCID);
				string localizedString2 = SPUtility.GetLocalizedString("$Resources:spscore,ManageSharedAppsDescription", null, (uint)CultureInfo.CurrentUICulture.LCID);
				string imageUrl = SPUrlUtility.CombineUrl(SPUtility.ContextLayoutsFolder, "/images/allcontent32.png");
				MenuItemTemplate menuItemTemplate2 = current.AddMenuItem("MenuItem_ViewAllSiteContents_ForAdmins", localizedString, imageUrl, localizedString2, "~siteLayouts/viewlsts.aspx", "");
				menuItemTemplate2.MenuGroupId = menuGroupId;
				menuItemTemplate2.Sequence = num + 1;
			}
		}
	}

	private void CustomizeQuickLaunch()
	{
		ContentPlaceHolder contentPlaceHolder = (ContentPlaceHolder)Page.Master.FindControl("PlaceHolderLeftNavBar");
		ContentPlaceHolder contentPlaceHolder2 = (ContentPlaceHolder)contentPlaceHolder.FindControl("PlaceHolderQuickLaunchBottom");
		string text = SPUrlUtility.CombineUrl(PersonalSiteUrl, SPUtility.ContextLayoutsFolder);
		if (!string.IsNullOrEmpty(text))
		{
			if (contentPlaceHolder2 != null)
			{
				SPLinkButton sPLinkButton = (SPLinkButton)contentPlaceHolder2.FindControl("idNavLinkViewAll");
				if (sPLinkButton != null)
				{
					sPLinkButton.NavigateUrl = SPUrlUtility.CombineUrl(text, "/viewlsts.aspx");
				}
				SPLinkButton sPLinkButton2 = (SPLinkButton)contentPlaceHolder2.FindControl("idNavLinkRecycleBin");
				if (sPLinkButton2 != null)
				{
					sPLinkButton2.NavigateUrl = SPUrlUtility.CombineUrl(text, "/recyclebin.aspx");
				}
				if (sPLinkButton != null && (PersonalWeb == null || (Profile != null && !Profile.IsSelf)))
				{
					sPLinkButton.Visible = false;
				}
			}
			SPLinkButton sPLinkButton3 = (SPLinkButton)contentPlaceHolder.FindControl("idNavLinkSiteHierarchy");
			if (sPLinkButton3 != null)
			{
				sPLinkButton3.NavigateUrl = SPUrlUtility.CombineUrl(text, "/viewlsts.aspx");
			}
		}
		SPHierarchyDataSourceControl sPHierarchyDataSourceControl = (SPHierarchyDataSourceControl)contentPlaceHolder.FindControl("TreeViewDataSource");
		if (sPHierarchyDataSourceControl != null && PersonalWeb != null)
		{
			sPHierarchyDataSourceControl.Web = PersonalWeb;
			sPHierarchyDataSourceControl.RootWebId = PersonalWeb.ID.ToString();
			sPHierarchyDataSourceControl.RootContextObject = null;
		}
	}

	protected override void OnUnload(EventArgs e)
	{
		base.OnUnload(e);
		if ((!(Page is PersonalWebPartPage) || (Profile != null && !Profile.IsSelf)) && PersonalWeb != null)
		{
			PersonalWeb.Close();
			PersonalWeb = null;
		}
	}
}
