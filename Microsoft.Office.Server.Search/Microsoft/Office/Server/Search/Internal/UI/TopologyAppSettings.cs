using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class TopologyAppSettings : SearchConfigWizardBase
{
	protected AccountPickerAndLink searchServiceCredentialAccountPicker;

	protected TextBox newSSANameTextBox;

	protected InputFormCustomValidator newSSANameValidator;

	protected EncodedLiteral existedSSANameLabel;

	protected CheckBox cloudSSACheckBox;

	protected IisWebServiceApplicationPoolSection searchAdminWebServiceApplicationPoolSection;

	protected IisWebServiceApplicationPoolSection searchMgrWebServiceApplicationPoolSection;

	protected string NewSSAName
	{
		get
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(newSSANameTextBox.Text))
			{
				return string.Empty;
			}
			return newSSANameTextBox.Text.Trim();
		}
		set
		{
			newSSANameTextBox.Text = value;
		}
	}

	protected string ExistedSSAName
	{
		get
		{
			return existedSSANameLabel.Text;
		}
		set
		{
			existedSSANameLabel.Text = value;
		}
	}

	private string SearchServiceAccountUsername
	{
		get
		{
			string text = searchServiceCredentialAccountPicker.Picker.SelectedValue;
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIdentityType(text) == IdentityType.SpecificUser)
			{
				text = searchServiceCredentialAccountPicker.Picker.ManagedAccount.Username;
			}
			return text;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentNullException("value");
			}
			ListItem listItem = null;
			switch (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIdentityType(value))
			{
			case IdentityType.LocalService:
				if (SPServer.Local.Role == SPServerRole.SingleServer)
				{
					ULS.SendTraceTag(7905477u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
					listItem = searchServiceCredentialAccountPicker.Picker.Items.FindByValue(value);
					if (listItem == null)
					{
						string text2 = (string)HttpContext.GetGlobalResourceObject("spadmin", "multipages_apppool_credentials_account_LocalService");
						listItem = new ListItem(text2, value);
						searchServiceCredentialAccountPicker.Picker.Items.Insert(0, listItem);
					}
					break;
				}
				return;
			case IdentityType.NetworkService:
				listItem = searchServiceCredentialAccountPicker.Picker.Items.FindByValue(value);
				if (listItem == null)
				{
					string text = (string)HttpContext.GetGlobalResourceObject("spadmin", "multipages_apppool_credentials_account_NetworkService");
					listItem = new ListItem(text, value);
					searchServiceCredentialAccountPicker.Picker.Items.Insert(0, listItem);
				}
				break;
			}
			listItem = searchServiceCredentialAccountPicker.Picker.Items.FindByValue(value);
			if (listItem == null)
			{
				string paramName = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceAccount_NotFoundInManagedAccountPicker), new object[1] { value });
				throw new ArgumentOutOfRangeException(paramName);
			}
			int selectedIndex = searchServiceCredentialAccountPicker.Picker.Items.IndexOf(listItem);
			searchServiceCredentialAccountPicker.Picker.SelectedIndex = selectedIndex;
		}
	}

	protected override void OnInit()
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU() && base.IsNewSSA)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyAppSettings_Exception_SPFNotSupported));
		}
		base.OnInit();
		if (!base.IsPostBack)
		{
			InitializeControls();
		}
		if (BtnOkBottom != null)
		{
			BtnOkBottom.Visible = false;
		}
		if (BtnCancelBottom != null)
		{
			BtnCancelBottom.Visible = false;
		}
		((DialogMaster)Page.Master).OkButton.Click += BtnOk_Click;
		searchMgrWebServiceApplicationPoolSection.Visible = true;
	}

	protected override void OnOkButtonClicked()
	{
		base.OnOkButtonClicked();
		PersistData();
		SetNextPageUrl("/_admin/search/TopologyConfigFinish.aspx");
	}

	protected override void OnGetPage()
	{
		base.OnGetPage();
		if (newSSANameTextBox.Visible)
		{
			newSSANameTextBox.Focus();
		}
		else if (searchServiceCredentialAccountPicker.Enabled)
		{
			searchServiceCredentialAccountPicker.Focus();
		}
		else
		{
			searchAdminWebServiceApplicationPoolSection.Focus();
		}
	}

	protected void ValidateNewSSAName(object sender, ServerValidateEventArgs e)
	{
		if (sender == null)
		{
			throw new ArgumentNullException("sender");
		}
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		e.IsValid = true;
		if (!(base.CurrentSearchApplicationGuid == Guid.Empty))
		{
			return;
		}
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(NewSSAName))
		{
			newSSANameValidator.ErrorMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_NewSSAName_Empty_Error);
			e.IsValid = false;
			return;
		}
		newSSANameValidator.ErrorMessage = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_NewSSAName_Duplication_Error), new object[1] { NewSSAName });
		foreach (SPServiceApplication searchApplication in SearchService.Service.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (searchServiceApplication != null && string.Equals(searchServiceApplication.Name, NewSSAName, StringComparison.OrdinalIgnoreCase))
			{
				e.IsValid = false;
			}
		}
	}

	private void InitializeControls()
	{
		if (base.CurrentSearchApplicationGuid != Guid.Empty)
		{
			if (base.CurrentSearchApplication == null)
			{
				throw new ArgumentNullException("CurrentSearchApplication");
			}
			pageTitle.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyAppSettings_EditMode_Title);
			Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication application = Microsoft.Office.Server.Search.Administration.SearchAdminWebService.GetApplication(base.CurrentSearchApplication);
			SPIisWebServiceApplicationPool sPIisWebServiceApplicationPool = null;
			if (application != null)
			{
				sPIisWebServiceApplicationPool = application.ApplicationPool;
			}
			if (sPIisWebServiceApplicationPool != null)
			{
				searchAdminWebServiceApplicationPoolSection.SetSelectedApplicationPool(sPIisWebServiceApplicationPool);
			}
			if (base.CurrentSearchApplication.ApplicationPool != null)
			{
				searchMgrWebServiceApplicationPoolSection.SetSelectedApplicationPool(base.CurrentSearchApplication.ApplicationPool);
			}
		}
		SPWeb contextWeb = SPControl.GetContextWeb(HttpContext.Current);
		if (contextWeb == null)
		{
			throw new ArgumentNullException("web");
		}
		bool allowUnsafeUpdates = contextWeb.AllowUnsafeUpdates;
		try
		{
			if (!allowUnsafeUpdates)
			{
				contextWeb.AllowUnsafeUpdates = true;
			}
			newSSANameTextBox.Visible = base.IsNewSSA;
			existedSSANameLabel.Visible = !base.IsNewSSA;
			if (base.IsNewSSA)
			{
				NewSSAName = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.SuggestNewSSAName();
			}
			else
			{
				ExistedSSAName = base.CurrentSearchApplication.Name;
				cloudSSACheckBox.Checked = base.CurrentSearchApplication.CloudIndex;
				cloudSSACheckBox.Enabled = false;
			}
			SearchServiceAccountUsername = Microsoft.Office.Server.Search.Administration.SearchConfigWizard.CurrentSearchAccountUsername;
			if (SearchService.Local == null)
			{
				throw new ArgumentNullException("SearchService.Local");
			}
			if (SearchService.Local.Applications == null)
			{
				throw new ArgumentNullException("SearchService.Local.Applications");
			}
			bool isEmpty = SearchService.Local.SearchApplications.IsEmpty;
			searchServiceCredentialAccountPicker.Enabled = isEmpty;
		}
		finally
		{
			if (!allowUnsafeUpdates)
			{
				contextWeb.AllowUnsafeUpdates = allowUnsafeUpdates;
			}
		}
	}

	private void PersistData()
	{
		if (!base.IsValid)
		{
			return;
		}
		SPIisWebServiceApplicationPool searchAdminApplicationPool = searchAdminWebServiceApplicationPoolSection.GetOrCreateApplicationPool();
		if (searchAdminApplicationPool == null)
		{
			throw new ArgumentNullException("searchAdminApplicationPool");
		}
		SPIisWebServiceApplicationPool mgrApplicationPool = null;
		mgrApplicationPool = searchMgrWebServiceApplicationPoolSection.GetOrCreateApplicationPool();
		if (mgrApplicationPool == null)
		{
			throw new ArgumentNullException("mgrApplicationPool");
		}
		base.CurrentSearchConfigWizard.UpdateIgnoreSPUpdatedConcurrencyException("TopologyAppSettings.PersistData", delegate
		{
			if (base.IsNewSSA)
			{
				base.CurrentSearchConfigWizard.NewSSAName = NewSSAName;
				base.CurrentSearchConfigWizard.NewSSACloudIndex = cloudSSACheckBox.Checked;
				if (searchServiceCredentialAccountPicker.Enabled && Microsoft.Office.Server.Search.Administration.SearchConfigWizard.CurrentSearchAccountUsername != SearchServiceAccountUsername)
				{
					base.CurrentSearchConfigWizard.OSearchAccountUsername = SearchServiceAccountUsername;
				}
				base.CurrentSearchConfigWizard.ActionType = Microsoft.Office.Server.Search.Administration.SearchConfigWizardActionType.CreateNewSSA;
			}
			else
			{
				base.CurrentSearchConfigWizard.ActionType = Microsoft.Office.Server.Search.Administration.SearchConfigWizardActionType.UpdateProperty;
			}
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsMOSSEnterpriseSKU() && base.IsNewSSA)
			{
				base.CurrentSearchConfigWizard.SSAType = Microsoft.Office.Server.Search.Administration.SearchConfigWizardSSAType.Default;
			}
			if (base.IsNewSSA || base.CurrentSearchApplication.ApplicationPool == null || base.CurrentSearchApplication.ApplicationPool.Name != mgrApplicationPool.Name)
			{
				base.CurrentSearchConfigWizard.SearchManagerWebServiceApplicationPool = mgrApplicationPool;
			}
			SPIisWebServiceApplicationPool sPIisWebServiceApplicationPool = null;
			if (!base.IsNewSSA)
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication application = Microsoft.Office.Server.Search.Administration.SearchAdminWebService.GetApplication(base.CurrentSearchApplication);
				if (application != null)
				{
					sPIisWebServiceApplicationPool = application.ApplicationPool;
				}
			}
			if (base.IsNewSSA || sPIisWebServiceApplicationPool == null || sPIisWebServiceApplicationPool.Name != searchAdminApplicationPool.Name)
			{
				base.CurrentSearchConfigWizard.SearchAdminWebServiceApplicationPool = searchAdminApplicationPool;
			}
		});
	}
}
