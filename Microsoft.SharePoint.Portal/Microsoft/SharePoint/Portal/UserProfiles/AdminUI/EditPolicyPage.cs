using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Portal.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditPolicyPage : ProfileAdminPage
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputForm InputForm1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormTextBox txtboxName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnOK;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormButtonAtBottom btnCancel;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected PageLevelError PageLevelError1;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormDropDownList drpPolicy;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormDropDownList drpDefaultPrivacy;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected InputFormCheckBox chkboxUserOverridePrivacy;

	private PrivacyPolicyItem m_PolicyItem;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public EditPolicyPage()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		Guid empty = Guid.Empty;
		try
		{
			empty = SPRequestParameterUtility.GetValue<Guid?>(HttpContext.Current.Request, "Id").Value;
			UserProfileManager currentUserProfileManager = ProfileAdminPage.CurrentUserProfileManager;
			PrivacyPolicyManager privacyPolicy = currentUserProfileManager.GetPrivacyPolicy();
			m_PolicyItem = (PrivacyPolicyItem)privacyPolicy[empty];
			if (m_PolicyItem.Id == PrivacyPolicyIdConstants.MyColleaguesRecommendations)
			{
				drpDefaultPrivacy.Visible = false;
				chkboxUserOverridePrivacy.Visible = false;
			}
		}
		catch
		{
			PageLevelError1.ErrorTextLocId = LocStringId.PrivacyPolicy_Edit_InvalidId_Text;
		}
		try
		{
			btnOK.Click += ButtonOK_Click;
			btnCancel.Click += ButtonCancel_Click;
			if (!Page.IsPostBack)
			{
				FillForm();
			}
		}
		catch (Exception ex)
		{
			btnOK.Visible = false;
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_GeneralError_Text;
			ULS.SendTraceTag(929593465u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditPolicy.OnLoad(): {0}.", ex);
		}
		base.OnLoad(e);
	}

	private void ButtonOK_Click(object sender, EventArgs e)
	{
		try
		{
			if (!SPUtility.ValidateFormDigest())
			{
				throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "PageSecurityValidationFailed"));
			}
			m_PolicyItem.DefaultPrivacy = (Privacy)int.Parse(drpDefaultPrivacy.SelectedValue, CultureInfo.InvariantCulture.NumberFormat);
			m_PolicyItem.PrivacyPolicy = (PrivacyPolicy)int.Parse(drpPolicy.SelectedValue, CultureInfo.InvariantCulture.NumberFormat);
			m_PolicyItem.UserOverridePrivacy = chkboxUserOverridePrivacy.Checked;
			m_PolicyItem.Commit();
			SPUtility.Redirect(GetRedirectUrl(), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
		}
		catch (UnauthorizedAccessException)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_ActionAccessDenied_Text;
		}
		catch (Exception ex2)
		{
			PageLevelError1.ErrorTextLocId = LocStringId.ProfileAdmin_GeneralInputError_Text;
			ULS.SendTraceTag(929593466u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EditPolicy.ButtonOK_Click(): {0}.", ex2);
		}
	}

	private void ButtonCancel_Click(object sender, EventArgs e)
	{
		SPUtility.Redirect(GetRedirectUrl(), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	private string GetRedirectUrl()
	{
		string text = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.LayoutsPageWithSubWebAndTenantCheck, "ManagePrivacyPolicy.aspx");
		if (m_PolicyItem != null)
		{
			text = text + "?Id=" + SPHttpUtility.UrlKeyValueEncode(m_PolicyItem.Id.ToString());
		}
		string value = SPRequestParameterUtility.GetValue<string>(HttpContext.Current.Request, "ApplicationID");
		return text + ((m_PolicyItem != null) ? "&" : "?") + SPHttpUtility.UrlKeyValueEncode("ApplicationID", value);
	}

	private void FillForm()
	{
		_InitPrivacy();
		_InitPolicy();
		txtboxName.Text = Microsoft.Office.Server.WebControls.UserProfileHelper.AdminUIGlobal.GetString(m_PolicyItem.DisplayName, fHttpEncode: false);
		txtboxName.Enabled = false;
		drpPolicy.SelectedValue = ((int)m_PolicyItem.PrivacyPolicy).ToString(CultureInfo.InvariantCulture.NumberFormat);
		drpDefaultPrivacy.SelectedValue = UserProfileGlobal.GetPublicOrPrivateAsString(m_PolicyItem.DefaultPrivacy);
		if (m_PolicyItem.Id == PrivacyPolicyIdConstants.MyColleaguesOnMySite)
		{
			drpPolicy.Enabled = false;
		}
		chkboxUserOverridePrivacy.Checked = m_PolicyItem.UserOverridePrivacy;
	}

	private void _InitPrivacy()
	{
		drpDefaultPrivacy.Items.Add(new ListItem(UserProfileGlobal.GetPublicOrPrivateLocalizedString(Privacy.Private), 16.ToString(CultureInfo.InvariantCulture.NumberFormat)));
		drpDefaultPrivacy.Items.Add(new ListItem(UserProfileGlobal.GetPublicOrPrivateLocalizedString(Privacy.Public), 1.ToString(CultureInfo.InvariantCulture.NumberFormat)));
	}

	private void _InitPolicy()
	{
		if (string.IsNullOrEmpty(m_PolicyItem.DisplayName))
		{
			drpPolicy.Items.Add(new ListItem(Microsoft.SharePoint.Portal.WebControls.UserProfileHelper.AdminUIGlobal.GetPrivacyPolicyLocalizedStringForProperty(PrivacyPolicy.Mandatory), 1.ToString(CultureInfo.InvariantCulture.NumberFormat)));
			drpPolicy.Items.Add(new ListItem(Microsoft.SharePoint.Portal.WebControls.UserProfileHelper.AdminUIGlobal.GetPrivacyPolicyLocalizedStringForProperty(PrivacyPolicy.OptIn), 2.ToString(CultureInfo.InvariantCulture.NumberFormat)));
			drpPolicy.Items.Add(new ListItem(Microsoft.SharePoint.Portal.WebControls.UserProfileHelper.AdminUIGlobal.GetPrivacyPolicyLocalizedStringForProperty(PrivacyPolicy.OptOut), 4.ToString(CultureInfo.InvariantCulture.NumberFormat)));
			drpPolicy.Items.Add(new ListItem(Microsoft.SharePoint.Portal.WebControls.UserProfileHelper.AdminUIGlobal.GetPrivacyPolicyLocalizedStringForProperty(PrivacyPolicy.Disabled), 8.ToString(CultureInfo.InvariantCulture.NumberFormat)));
		}
		else
		{
			drpPolicy.Items.Add(new ListItem(Microsoft.SharePoint.Portal.WebControls.UserProfileHelper.AdminUIGlobal.GetPrivacyPolicyLocalizedStringNonProperty(PrivacyPolicy.Mandatory), 1.ToString(CultureInfo.InvariantCulture.NumberFormat)));
			drpPolicy.Items.Add(new ListItem(Microsoft.SharePoint.Portal.WebControls.UserProfileHelper.AdminUIGlobal.GetPrivacyPolicyLocalizedStringNonProperty(PrivacyPolicy.Disabled), 8.ToString(CultureInfo.InvariantCulture.NumberFormat)));
		}
	}
}
