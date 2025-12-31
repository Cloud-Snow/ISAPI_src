using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ProfileSynchronizationServiceProvisionPage : ProfileAdminPage
{
	protected InputFormButtonAtBottom btnOK;

	protected InputFormButtonAtBottom btnCancel;

	protected InputFormDropDownList drpChooseUPA;

	protected InputFormSectionHelpText existingUPAHasSyncService;

	protected InputFormTextBox txtboxUsername;

	protected InputFormTextBox txtboxPassword;

	protected InputFormTextBox txtboxConfirmPassword;

	protected PageLevelError PageLevelError;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnLoad(EventArgs e)
	{
		btnOK.Click += ButtonOK_Click;
		btnCancel.Click += ButtonCancel_Click;
		drpChooseUPA.SelectedIndexChanged += UPASelectionChanged;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnInit(EventArgs e)
	{
		InitializeComponent();
		try
		{
			base.OnInit(e);
		}
		catch (UserProfileApplicationNotAvailableException)
		{
		}
	}

	private void InitializeComponent()
	{
		_FillAvailableUserProfileApplicationsDropDown();
	}

	private bool _FillAvailableUserProfileApplicationsDropDown()
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			return false;
		}
		Microsoft.Office.Server.Administration.UserProfileService value = local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
		if (value == null)
		{
			return false;
		}
		foreach (UserProfileApplication application in value.Applications)
		{
			if (application.Status == SPObjectStatus.Online)
			{
				ListItem item = new ListItem(application.DisplayName, application.Name);
				drpChooseUPA.Items.Add(item);
			}
		}
		existingUPAHasSyncService.Visible = false;
		OnNewUPASelected();
		return drpChooseUPA.Items.Count > 0;
	}

	private UserProfileApplication FindSelectedUserProfileApplication()
	{
		string selectedValue = drpChooseUPA.SelectedValue;
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			return null;
		}
		Microsoft.Office.Server.Administration.UserProfileService value = local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
		if (value == null)
		{
			return null;
		}
		foreach (UserProfileApplication application in value.Applications)
		{
			if (application.Status == SPObjectStatus.Online && application.DisplayName.Equals(selectedValue, StringComparison.CurrentCulture))
			{
				return application;
			}
		}
		return null;
	}

	private static ProfileSynchronizationServiceInstance FindSelectedProfileSynchronizationServiceInstance(ref Guid guidProfileSyncInstanceId)
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			return null;
		}
		ProfileSynchronizationServiceInstance result = null;
		string valueCheckType = SPRequestParameterUtility.GetValueCheckType<Guid>(HttpContext.Current.Request, "ProfileSynchronizationServiceInstanceId");
		if (string.IsNullOrEmpty(valueCheckType))
		{
			return result;
		}
		guidProfileSyncInstanceId = new Guid(valueCheckType);
		ProfileSynchronizationService value = local.Services.GetValue<ProfileSynchronizationService>("FIMSynchronizationService");
		if (value == null)
		{
			return result;
		}
		foreach (ProfileSynchronizationServiceInstance instance in value.Instances)
		{
			if (instance.Id == guidProfileSyncInstanceId)
			{
				result = instance;
				break;
			}
		}
		return result;
	}

	private void UPASelectionChanged(object sender, EventArgs e)
	{
		OnNewUPASelected();
	}

	private void OnNewUPASelected()
	{
		UserProfileApplication userProfileApplication = FindSelectedUserProfileApplication();
		if (userProfileApplication == null)
		{
			PageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.ProfileSynchronizationServiceProvisionNoUPApplication);
			return;
		}
		if (userProfileApplication.IsUpscaleILMUsed)
		{
			PageLevelError.ErrorTextLocId = LocStringId.ProfileAdmin_IsExternalILM_Text;
			return;
		}
		if (userProfileApplication.NoILMUsed)
		{
			PageLevelError.ErrorTextLocId = LocStringId.ProfileAdmin_NoInternalILM_Text;
			return;
		}
		Guid guidProfileSyncInstanceId = Guid.Empty;
		ProfileSynchronizationServiceInstance profileSynchronizationServiceInstance = FindSelectedProfileSynchronizationServiceInstance(ref guidProfileSyncInstanceId);
		if (!(profileSynchronizationServiceInstance == null))
		{
			if (string.IsNullOrEmpty(userProfileApplication.ILMMachineName) || userProfileApplication.ILMMachineName.Equals(profileSynchronizationServiceInstance.Server.Address))
			{
				existingUPAHasSyncService.Visible = false;
			}
			else
			{
				existingUPAHasSyncService.Visible = true;
			}
			txtboxUsername.Text = userProfileApplication.Farm.TimerService.ProcessIdentity.Username;
			txtboxUsername.Enabled = false;
		}
	}

	private void ButtonOK_Click(object sender, EventArgs e)
	{
		UserProfileApplication userProfileApplication = FindSelectedUserProfileApplication();
		if (userProfileApplication == null)
		{
			PageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.ProfileSynchronizationServiceProvisionNoUPApplication);
			return;
		}
		if (userProfileApplication.IsUpscaleILMUsed)
		{
			PageLevelError.ErrorTextLocId = LocStringId.ProfileAdmin_IsExternalILM_Text;
			return;
		}
		if (userProfileApplication.NoILMUsed)
		{
			PageLevelError.ErrorTextLocId = LocStringId.ProfileAdmin_NoInternalILM_Text;
			return;
		}
		if (string.IsNullOrEmpty(txtboxUsername.Text))
		{
			PageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_Schedule_UsernameRequired_Text);
			return;
		}
		if (string.IsNullOrEmpty(txtboxPassword.Text))
		{
			PageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_Schedule_PasswordRequired_Text);
			return;
		}
		if (txtboxPassword.Text != txtboxConfirmPassword.Text)
		{
			PageLevelError.ErrorText = StringResourceManager.GetString(LocStringId.ProfileAdmin_Schedule_PasswordMismatched_Error_Text);
			return;
		}
		string text = txtboxUsername.Text;
		string text2 = txtboxPassword.Text;
		Guid guidProfileSyncInstanceId = Guid.Empty;
		ProfileSynchronizationServiceInstance profileSynchronizationServiceInstance = FindSelectedProfileSynchronizationServiceInstance(ref guidProfileSyncInstanceId);
		if (profileSynchronizationServiceInstance == null)
		{
			return;
		}
		profileSynchronizationServiceInstance.Status = SPObjectStatus.Provisioning;
		profileSynchronizationServiceInstance.IsProvisioned = false;
		profileSynchronizationServiceInstance.UserProfileApplicationGuid = userProfileApplication.Id;
		profileSynchronizationServiceInstance.Update();
		try
		{
			userProfileApplication.SetSynchronizationMachine(profileSynchronizationServiceInstance.Server.Address, guidProfileSyncInstanceId, text, text2);
		}
		catch (Exception ex)
		{
			profileSynchronizationServiceInstance = profileSynchronizationServiceInstance.Clone() as ProfileSynchronizationServiceInstance;
			profileSynchronizationServiceInstance.Status = SPObjectStatus.Disabled;
			profileSynchronizationServiceInstance.IsProvisioned = false;
			profileSynchronizationServiceInstance.Update();
			if (ex is InvalidOperationException)
			{
				PageLevelError.ErrorText = ex.Message;
				return;
			}
			throw;
		}
		RedirectToServersPage();
	}

	private void ButtonCancel_Click(object sender, EventArgs e)
	{
		Guid guidProfileSyncInstanceId = Guid.Empty;
		ProfileSynchronizationServiceInstance profileSynchronizationServiceInstance = FindSelectedProfileSynchronizationServiceInstance(ref guidProfileSyncInstanceId);
		if (!(profileSynchronizationServiceInstance == null))
		{
			profileSynchronizationServiceInstance.Status = SPObjectStatus.Disabled;
			profileSynchronizationServiceInstance.IsProvisioned = false;
			profileSynchronizationServiceInstance.Update();
			RedirectToServersPage();
		}
	}

	private static void RedirectToServersPage()
	{
		string text = "Server.aspx?ServerId=";
		Guid guidProfileSyncInstanceId = Guid.Empty;
		ProfileSynchronizationServiceInstance profileSynchronizationServiceInstance = FindSelectedProfileSynchronizationServiceInstance(ref guidProfileSyncInstanceId);
		if (profileSynchronizationServiceInstance != null)
		{
			string text2 = profileSynchronizationServiceInstance.Server.Id.ToString();
			text += text2;
		}
		SPUtility.Redirect(ResourceFilePath.StsGlobalAdminPageUrl(text), SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	public ProfileSynchronizationServiceProvisionPage()
	{
	}
}
