using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ProfileManager : ProfileAdminPage
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected LabelLoc lblNumProfiles;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected LabelLoc lblFilterNumProfiles;

	protected LabelLoc lblPageDescription;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ButtonLoc btnFind;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected TextBoxLoc txtSearch;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected ProfileQueryUsers ProfileQuery;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected bool m_ShowActive;

	private ProfileType m_propProfileType;

	private UserProfileManager m_upManager;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ProfileManager()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "ConsoleView");
		if (value == null || StringSupport.StringCompareInvariantCulture(value, "Active", ignoreCase: true) == 0)
		{
			m_ShowActive = true;
		}
		else
		{
			m_ShowActive = false;
		}
		ProfileQuery.bShowActive = m_ShowActive;
		if (m_propProfileType == ProfileType.Organization)
		{
			PageTitle1.LocId = LocStringId.OrgProfileManage_PageTitle_Text;
			PageHeader1.LocId = LocStringId.OrgProfileManage_PageTitle_Text;
			lblPageDescription.Text = StringResourceManager.GetString(LocStringId.OrgProfileManage_Description_Text);
		}
		if (PeopleSetup.OnlyBasicFeaturesInstalled() && m_propProfileType == ProfileType.User)
		{
			lblPageDescription.Text = StringResourceManager.GetString(LocStringId.UserProfileManage_DescriptionBasic_Text);
		}
		try
		{
			m_upManager = ProfileAdminPage.CurrentUserProfileManager;
			SiteContext currentSiteContext = ProfileAdminPage.CurrentSiteContext;
			ProfileSubtypeProperty propertyByName = m_upManager.DefaultProfileSubtypeProperties.GetPropertyByName("AccountName");
			ProfileSubtypeProperty propertyByName2 = m_upManager.DefaultProfileSubtypeProperties.GetPropertyByName("PreferredName");
			ProfileSubtypeProperty propertyByName3 = m_upManager.DefaultProfileSubtypeProperties.GetPropertyByName("WorkEmail");
			txtSearch.MaxLength = min(propertyByName.CoreProperty.Length, min(propertyByName2.CoreProperty.Length, propertyByName3.CoreProperty.Length));
			if (m_propProfileType == ProfileType.User)
			{
				lblNumProfiles.Text = AdminUIGlobal.ToStringWithNumberFormat(m_upManager.Count, currentSiteContext, 0);
			}
			else
			{
				OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(ProfileAdminPage.CurrentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
				lblNumProfiles.Text = AdminUIGlobal.ToStringWithNumberFormat(organizationProfileManager.Count, currentSiteContext, 0);
			}
		}
		catch
		{
		}
		HandlePostBacks();
		base.OnLoad(e);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (ProfileQuery.TotalMatches >= ProfileQuery.MaxMatchingItemsNumber)
		{
			PageLevelError.ErrorText = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.UserProfileManage_TooManyResults_Text), new object[1] { AdminUIGlobal.ToStringWithNumberFormat(ProfileQuery.MaxMatchingItemsNumber, SiteContext.Current, 0) });
			PageLevelError.Image = PageLevelErrorImage.Warning;
		}
	}

	private int min(int a, int b)
	{
		if (a >= b)
		{
			return b;
		}
		return a;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		btnFind.Attributes.Add("onClick", "javascript:" + SPHttpUtility.NoEncode("RestartNumberingAndSubmit") + "();");
		ProfileQuery.StartsWith = txtSearch;
		m_propProfileType = ProfileType.User;
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ProfileType");
		if (value == "Organization")
		{
			m_propProfileType = ProfileType.Organization;
		}
		base.OnInit(e);
	}

	private static string GetSiteUrlHelper(Guid guid)
	{
		UserProfileManager userProfileManager = new UserProfileManager(ProfileAdminPage.CurrentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
		UserProfile userProfile = userProfileManager.GetUserProfile(guid);
		string text = (string)userProfile["PersonalSpace"].Value;
		if (text == null || text.Length <= 0 || text == "SPSSITEERROR")
		{
			throw new UserProfileException(StringResourceManager.GetString(LocStringId.UserProfileManage_ManagePersonalSiteError_Text));
		}
		return PersonalSpaceGlobal.EnsureTrailingSlash(userProfile.PersonalUrl.AbsoluteUri);
	}

	private void HandlePostBacks()
	{
		if (!Page.IsPostBack)
		{
			return;
		}
		HttpRequest request = HttpContext.Current.Request;
		string text = string.Empty;
		try
		{
			if (!string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(request, "__ParamDelP__", SPRequestParameterSource.Form)))
			{
				text = StringResourceManager.GetString(LocStringId.UserProfileManage_DeleteProfileError_Text);
				switch (m_propProfileType)
				{
				case ProfileType.User:
				{
					UserProfileManager userProfileManager = new UserProfileManager(ProfileAdminPage.CurrentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
					userProfileManager.RemoveUserProfile(SPRequestParameterUtility.GetValue<Guid?>(request, "__ParamDelP__", SPRequestParameterSource.Form).Value);
					break;
				}
				case ProfileType.Organization:
					RemoveOrgProfile(SPRequestParameterUtility.GetValue<Guid?>(request, "__ParamDelP__", SPRequestParameterSource.Form).Value);
					break;
				}
			}
			else if (!string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(request, "__ParamMngPS__", SPRequestParameterSource.Form)))
			{
				text = StringResourceManager.GetString(LocStringId.UserProfileManage_ManagePersonalSiteError_Text);
				string siteUrlHelper = GetSiteUrlHelper(SPRequestParameterUtility.GetValue<Guid?>(request, "__ParamMngPS__", SPRequestParameterSource.Form).Value);
				string text2 = "_layouts/settings.aspx";
				SPUtility.Redirect(siteUrlHelper + text2, SPRedirectFlags.Trusted | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
			else if (!string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(request, "__ParamAddPSOwners__", SPRequestParameterSource.Form)))
			{
				text = StringResourceManager.GetString(LocStringId.UserProfileManage_ManagePersonalSiteError_Text);
				string siteUrlHelper2 = GetSiteUrlHelper(SPRequestParameterUtility.GetValue<Guid?>(request, "__ParamAddPSOwners__", SPRequestParameterSource.Form).Value);
				using SPSite sPSite = new SPSite(siteUrlHelper2);
				if (ProfileAdminPage.IsTenantAdmin)
				{
					string resourceFileUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWeb, "TA_SiteCollectionOwnersDialog.aspx");
					resourceFileUrl = UrlUtility.SafeAppendQueryStringParameter(resourceFileUrl, "site", siteUrlHelper2);
					string script = "function ShowAddOwnerDialog() { \r\n                                var showDialog = function() {\r\n                                    var href = '" + SPHttpUtility.EcmaScriptStringLiteralEncode(resourceFileUrl) + "';\r\n                                    var dialogOptions = {width:640, height:340};\r\n                                    dialogOptions.title = SP.Res.tenantAdmin_SiteCollectionOwnersDialogTitle;\r\n                                    SP.SOD.executeFunc('sp.ui.dialog.js', 'SP.UI.ModalDialog.commonModalDialogOpen', function() { SP.UI.ModalDialog.commonModalDialogOpen(href, dialogOptions, null, null); });\r\n                                };\r\n                                SP.SOD.executeFunc('sp.res.resx', 'SP.Res.tenantAdmin_SiteCollectionOwnersDialogTitle', showDialog);\r\n                            }\r\n                            _spBodyOnLoadFunctionNames.push('ShowAddOwnerDialog');";
					SPPageContentManager.RegisterStartupScript(Page, GetType(), "__ADDOWNERDLG__", script);
				}
				else
				{
					string strUrl = "/_admin/owners.aspx";
					strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "SiteId", sPSite.ID.ToString());
					SPUtility.Redirect(strUrl, SPRedirectFlags.Trusted | SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
				}
			}
		}
		catch (UserNotFoundException)
		{
			PageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.UserProfileLoader_Error_UserNotFound_Text);
		}
		catch (RemoveUserFailedException)
		{
			PageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.UserProfileLoader_Error_UserNotFound_Text);
		}
		catch (FileNotFoundException)
		{
			PageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.SiteList_SitePathNotFound_Text);
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(929593703u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileQueryUsers.HandlePostBacks(): {0}.", ex4);
			if (!string.IsNullOrEmpty(text))
			{
				PageLevelError.ErrorText = text;
			}
		}
		if (string.IsNullOrEmpty(SPRequestParameterUtility.GetValue<string>(request, "__ParamDelC__", SPRequestParameterSource.Form)))
		{
			return;
		}
		string value = SPRequestParameterUtility.GetValue<string>(request, "cbCheckedUsers", SPRequestParameterSource.Form);
		if (value == null || value.Length <= 0)
		{
			return;
		}
		bool flag = true;
		int num = 0;
		checked
		{
			while (flag)
			{
				int num2 = value.IndexOf(",", num);
				if (num2 == -1)
				{
					num2 = value.Length;
					flag = false;
				}
				string text3 = value.Substring(num, num2 - num);
				num = num2 + 1;
				try
				{
					switch (m_propProfileType)
					{
					case ProfileType.User:
					{
						UserProfileManager userProfileManager2 = new UserProfileManager(ProfileAdminPage.CurrentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
						userProfileManager2.RemoveUserProfile(new Guid(text3));
						break;
					}
					case ProfileType.Organization:
						RemoveOrgProfile(new Guid(text3));
						break;
					}
				}
				catch (Exception ex5)
				{
					ULS.SendTraceTag(929593704u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Failed to delete user id '{0}': {1}.", text3, ex5);
				}
			}
		}
	}

	[Obsolete("This method is no longer supported.")]
	private static void RemoveOrgProfile(Guid profileGuid)
	{
		OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(ProfileAdminPage.CurrentApplicationProxy, ProfileAdminPage.CurrentPartitionId);
		OrganizationProfile organizationProfile = organizationProfileManager.GetOrganizationProfile(profileGuid);
		if (organizationProfile.Parent != null)
		{
			OrganizationProfile[] children = organizationProfile.GetChildren();
			foreach (OrganizationProfile organizationProfile2 in children)
			{
				organizationProfile2.Parent = organizationProfile.Parent;
				organizationProfile2.Commit();
			}
			organizationProfileManager.RemoveProfile(organizationProfile);
		}
	}
}
