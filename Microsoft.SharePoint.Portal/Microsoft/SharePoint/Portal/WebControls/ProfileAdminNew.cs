using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProfileAdminNew : ProfileUI
{
	private ProfileBase m_parentProfile;

	private ProfileManagerBase m_profileManager;

	public ProfileAdminNew()
	{
		try
		{
			HttpRequest request = HttpContext.Current.Request;
			string text = string.Empty;
			if (SPRequestParameterUtility.GetValue<string>(request, "q") != null)
			{
				text = "?q=" + SPHttpUtility.UrlKeyValueEncode(SPRequestParameterUtility.GetValue<string>(request, "q"));
				if (SPRequestParameterUtility.GetValue<string>(request, "ConsoleView") != null)
				{
					text = text + "&ConsoleView=" + SPHttpUtility.UrlKeyValueEncode(SPRequestParameterUtility.GetValue<string>(request, "ConsoleView"));
				}
			}
			if (SPRequestParameterUtility.GetValue<string>(request, "ParentID") != null && SPRequestParameterUtility.GetValue<string>(request, "ParentType") != null)
			{
				long value = SPRequestParameterUtility.GetValue<long?>(request, "ParentID").Value;
				if (SPRequestParameterUtility.GetValue<string>(request, "ParentType").Equals(ProfileType.Organization.ToString(), StringComparison.InvariantCultureIgnoreCase))
				{
					m_profileManager = new OrganizationProfileManager();
					m_parentProfile = (m_profileManager as OrganizationProfileManager).GetOrganizationProfile(value);
				}
				else if (SPRequestParameterUtility.GetValue<string>(request, "ParentType").Equals(ProfileType.User.ToString(), StringComparison.InvariantCultureIgnoreCase))
				{
					m_profileManager = new UserProfileManager(ProfileUI.CurrentApplicationProxy, ProfileUI.CurrentPartitionId);
					m_parentProfile = (m_profileManager as UserProfileManager).GetUserProfile(value);
				}
			}
			if (SPRequestParameterUtility.GetValue<string>(request, "RedirectToProfileOnSave") != null)
			{
				base.RedirectToProfileOnSave = SPRequestParameterUtility.GetValue<bool?>(request, "RedirectToProfileOnSave").Value;
			}
			base.DefaultReturnUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "ProfMngr.aspx") + text;
			base.ShowMappedIcon = true;
			base.IsEditMode = true;
			base.IsNewMode = true;
			base.IgnoreIsEditableFlags = true;
			base.IgnoreLoadedProfile = true;
			base.FirstPageElementId = "SettingsOrReturnURL";
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1890372u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileAdminNew: Unhandled exception inside constructor: " + ex.ToString());
			throw;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (!Page.IsPostBack)
		{
			PeopleEditor peopleEditor = (PeopleEditor)FindControl(m_strPropertyEditPrefix_Id + FixPropertyNameID("AccountName"));
			if (peopleEditor != null)
			{
				SPPageContentManager.RegisterStartupScript(Page, GetType(), "FirstFocus", "\r\n                    function setFirstFocus()\r\n                    {\r\n                        var accountName=document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(peopleEditor.ClientID + "_upLevelDiv") + "');\r\n                        if(accountName!=null)\r\n                            accountName.focus();\r\n                    }\r\n                    setTimeout('setFirstFocus()', 1000);\r\n                    ");
			}
		}
	}

	protected override void Save_Click(object sender, ToolBarButtonClickEventArgs e)
	{
		try
		{
			HttpRequest request = HttpContext.Current.Request;
			ProfileBase profileBase = null;
			ProfileSubtypeProperty prop = null;
			PeopleEditor peopleEditor = (PeopleEditor)FindControl(m_strPropertyEditPrefix_Id + FixPropertyNameID("AccountName"));
			string strAccountName = null;
			if (peopleEditor != null)
			{
				peopleEditor.Validate();
				if (peopleEditor.ResolvedEntities.Count == 0)
				{
					prop = objLoader.GetProperty("AccountName").SubtypeProperty;
					SetFormError(LocStringId.UserProfileCreator_Error_NotAllRequiredFields_Text);
					SetValidationError(prop, LocStringId.UserProfileEditor_Error_RequiredField_Text);
				}
				else
				{
					strAccountName = (string)peopleEditor.Accounts[0];
				}
			}
			if (IsFormError())
			{
				return;
			}
			try
			{
				string text = _GetSelectedSubtypeName();
				if (string.IsNullOrEmpty(text))
				{
					text = ProfileSubtypeManager.GetDefaultProfileName(objLoader.Type);
				}
				if (objLoader.Type == ProfileType.Organization)
				{
					ProfileSubtype profileSubtype = objLoader.ProfileManager.ProfileSubtypeManager.GetProfileSubtype(text);
					ProfilesEditor profilesEditor = (ProfilesEditor)FindControl(m_strPropertyEditPrefix_Id + FixPropertyNameID("SPS-Parent"));
					if (profilesEditor != null)
					{
						List<ProfileBase> profiles = profilesEditor.Profiles;
						if (profiles.Count > 0)
						{
							m_parentProfile = profiles[0];
						}
					}
					profileBase = ((OrganizationProfileManager)objLoader.LoadedProfileManager).CreateOrganizationProfile(profileSubtype, m_parentProfile);
				}
				else if (objLoader.Type == ProfileType.User)
				{
					string text2 = SPRequestParameterUtility.GetValue<string>(request, m_strPropertyEditPrefix_ClientId + "PreferredName", SPRequestParameterSource.Form);
					if (string.IsNullOrEmpty(text2))
					{
						PickerEntity pickerEntity = (PickerEntity)peopleEditor.ResolvedEntities[0];
						if (pickerEntity != null)
						{
							text2 = pickerEntity.DisplayText;
						}
					}
					profileBase = objLoader.ProfileManager.CreateUserProfile(strAccountName, text2);
				}
			}
			catch (UserExistsException)
			{
				SetFormError(LocStringId.UserProfileCreator_Error_UserAlreadyExists_Text);
			}
			catch (UnauthorizedAccessException)
			{
				SetFormError(LocStringId.UserProfileEditor_Error_UnauthorizedAccess_Text);
			}
			catch (UserNotFoundException)
			{
				SetFormError();
				SetValidationError(prop, LocStringId.UserProfileCreator_Error_UserNotFound_Text);
			}
			catch (UserNameFormatException)
			{
				SetFormError();
				if (objLoader.ProfileManager.AccountNameFormat.Equals(UserFormat.NTAccountName))
				{
					SetValidationError(prop, LocStringId.UserProfileEditor_Error_PersonAccountFormatDomain_Text);
				}
				else if (objLoader.ProfileManager.AccountNameFormat.Equals(UserFormat.UserPrincipalName))
				{
					SetValidationError(prop, LocStringId.UserProfileEditor_Error_PersonAccountFormatPrincipal_Text);
				}
			}
			catch
			{
				SetFormError(LocStringId.UserProfileCreator_Error_CouldNotCreate_Text);
			}
			if (IsFormError())
			{
				return;
			}
			if (SaveProfile(profileBase, bIgnoreEmpty: true))
			{
				string empty = string.Empty;
				empty = ((!base.RedirectToProfileOnSave) ? base.ReturnUrl : profileBase.PublicUrl.ToString());
				empty = ProfileUI.GetFullReturnUrl(empty);
				SPUtility.Redirect(empty, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
			}
			if (!IsFormError())
			{
				return;
			}
			try
			{
				objLoader.LoadedProfileManager.RemoveProfile(profileBase);
			}
			catch
			{
			}
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(1890373u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ProfileAdminNew: Unhandled exception inside Save_Click: " + ex5.ToString());
			throw;
		}
	}
}
