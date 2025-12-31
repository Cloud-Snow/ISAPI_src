using System;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Security.Principal;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Search.Internal.UI;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPSearchServiceInstanceSettings : GlobalAdminPageBase
{
	protected Literal pageTitle;

	protected Literal pageTitleArea;

	protected InputFormControl standaloneAccountService;

	protected InputFormRadioButton radPredefinedAccountService;

	protected InputFormRadioButton radConfigurableAccountService;

	protected DropDownList ddlPredefinedAccountsService;

	protected RequiredFieldValidator reqvalPredefinedAccountsService;

	protected AccountPickerAndLink standaloneSPSearchServiceAccountPicker;

	protected InputFormControl farmAccountService;

	protected AccountPickerAndLink farmSPSearchServiceAccountPicker;

	protected InputFormControl standaloneAccount;

	protected InputFormRadioButton radPredefinedAccount;

	protected InputFormRadioButton radConfigurableAccount;

	protected DropDownList ddlPredefinedAccounts;

	protected TextBox txtUserName;

	protected TextBox txtPassword;

	protected RequiredFieldValidator reqvalPredefinedAccounts;

	protected CustomValidator ValUserLogon;

	protected InputFormControl farmAccount;

	protected TextBox txtUserNameInFarm;

	protected TextBox txtPasswordInFarm;

	protected CustomValidator ValUserLogonInFarm;

	protected ContentDatabaseSection SearchDatabaseSection;

	protected SchedulePicker timerSchedulePicker;

	protected Button BtnSubmit;

	protected CustomValidator pageValidator;

	private SPServer m_Server;

	private SPSearchServiceInstance m_searchServiceInstance;

	private bool m_isStandalone;

	protected override string[] RequiredPageParameters => new string[1] { "ServerId" };

	public override string PageToRedirectOnCancel => "/_admin/Server.aspx?ServerId=" + m_Server.Id.ToString();

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string text = ViewState["ServerId"] as string;
		if (!GlobalAdminPageBase.IsValidGuid(text))
		{
			RedirectToErrorPage(string.Format(StringResourceManager.GetString(LocStringId.MissingServerId), text));
			return;
		}
		Guid id = new Guid(text);
		m_Server = SPFarm.Local.Servers.GetValue<SPServer>(id);
		if (null == m_Server)
		{
			RedirectToErrorPage(string.Format(StringResourceManager.GetString(LocStringId.MissingServerId), text));
			return;
		}
		m_searchServiceInstance = m_Server.ServiceInstances.GetValue<SPSearchServiceInstance>();
		if (null == m_searchServiceInstance)
		{
			RedirectToErrorPage(string.Format(StringResourceManager.GetString(LocStringId.SPMissingServiceInstanceOnServer), m_Server.Address));
			return;
		}
		m_isStandalone = SPServer.LocalServerRole == SPServerRole.SingleServer;
		if (m_isStandalone)
		{
			ULS.SendTraceTag(7905475u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			farmAccountService.Visible = false;
			farmAccount.Visible = false;
		}
		else
		{
			standaloneAccountService.Visible = false;
			standaloneAccount.Visible = false;
		}
		if (!base.IsPostBack)
		{
			SPSearchService sPSearchService = m_searchServiceInstance.Service as SPSearchService;
			PopulateServiceAccount(sPSearchService.ProcessIdentity);
			PopulateAccount(sPSearchService.ProcessIdentity, sPSearchService.CrawlAccount);
			SPSearchJobDefinition searchJobDefinition = SPSearchJobDefinition.GetSearchJobDefinition(sPSearchService);
			if (searchJobDefinition == null)
			{
				timerSchedulePicker.ScheduleString = SPSearchJobDefinition.CreationScheduleString;
			}
			else
			{
				timerSchedulePicker.ScheduleString = searchJobDefinition.Schedule.ToString();
			}
			if (m_searchServiceInstance.SearchDatabase != null)
			{
				SearchDatabaseSection.ConnectionString = m_searchServiceInstance.SearchDataConnectionString;
				if (m_searchServiceInstance.Status == SPObjectStatus.Online)
				{
					SearchDatabaseSection.DisplayMode = ContentDatabaseSectionMode.AuthenticationEdit;
				}
				if (m_searchServiceInstance.SearchDatabase != null)
				{
					SPDatabaseServiceInstance failoverServiceInstance = m_searchServiceInstance.SearchDatabase.FailoverServiceInstance;
					if (failoverServiceInstance != null)
					{
						SearchDatabaseSection.FailoverDatabaseServer = failoverServiceInstance.NormalizedDataSource;
					}
				}
			}
			else
			{
				SearchDatabaseSection.DatabaseServer = SPWebService.ContentService.DefaultDatabaseInstance.NormalizedDataSource;
				int num = m_searchServiceInstance.Server.Name.IndexOf('.');
				SearchDatabaseSection.DatabaseName = "WSS_Search_" + ((num > 0) ? m_searchServiceInstance.Server.Name.Substring(0, num) : m_searchServiceInstance.Server.Name);
			}
		}
		if (m_isStandalone)
		{
			ddlPredefinedAccountsService.SelectedIndexChanged += delegate
			{
				ddlPredefinedAccounts.SelectedIndex = ddlPredefinedAccountsService.SelectedIndex;
			};
			radPredefinedAccountService.CheckedChanged += SelectAccountOptionChangedService;
			radConfigurableAccountService.CheckedChanged += SelectAccountOptionChangedService;
			ddlPredefinedAccounts.SelectedIndex = ddlPredefinedAccountsService.SelectedIndex;
			radPredefinedAccount.Enabled = radPredefinedAccountService.Checked;
			if (!radPredefinedAccount.Enabled)
			{
				radPredefinedAccount.Checked = false;
			}
			radConfigurableAccount.Checked = !radPredefinedAccount.Checked;
			bool flag = radConfigurableAccount.Checked;
			reqvalPredefinedAccounts.Enabled = !flag;
			txtUserName.Enabled = flag;
			txtPassword.Enabled = flag;
		}
	}

	protected void SelectAccountOptionChangedService(object sender, EventArgs args)
	{
		bool enabled = radPredefinedAccountService.Checked;
		bool enabled2 = radConfigurableAccountService.Checked;
		ddlPredefinedAccountsService.Enabled = enabled;
		reqvalPredefinedAccountsService.Enabled = enabled;
		standaloneSPSearchServiceAccountPicker.Enabled = enabled2;
	}

	protected void ValidateUserLogonServiceInFarm(object sender, ServerValidateEventArgs e)
	{
		e.IsValid = ValidateAccountPicker(farmSPSearchServiceAccountPicker);
	}

	private bool ValidateAccountPicker(AccountPickerAndLink accountPicker)
	{
		CheckAccountPickerArgument(accountPicker);
		return accountPicker.Picker.ManagedAccount != null;
	}

	private static void CheckAccountPickerArgument(AccountPickerAndLink accountPicker)
	{
		if (accountPicker == null)
		{
			throw new ArgumentNullException("accountPicker");
		}
		if (accountPicker.Picker == null)
		{
			throw new ArgumentNullException("accountPicker.Picker");
		}
	}

	protected void ValidateUserLogonInFarm(object sender, ServerValidateEventArgs e)
	{
		SPSearchService sPSearchService = m_searchServiceInstance.Service as SPSearchService;
		string crawlAccount = sPSearchService.CrawlAccount;
		if (string.IsNullOrEmpty(crawlAccount))
		{
			e.IsValid = ValidateCredentials(sPSearchService.ProcessIdentity.Username, txtUserNameInFarm.Text, txtPasswordInFarm.Text);
		}
		else
		{
			e.IsValid = ValidateCredentials(crawlAccount, txtUserNameInFarm.Text, txtPasswordInFarm.Text);
		}
	}

	protected void ValidateUserLogonService(object sender, ServerValidateEventArgs e)
	{
		e.IsValid = ValidateAccountPicker(standaloneSPSearchServiceAccountPicker);
	}

	protected void ValidateUserLogon(object sender, ServerValidateEventArgs e)
	{
		SPSearchService sPSearchService = m_searchServiceInstance.Service as SPSearchService;
		string crawlAccount = sPSearchService.CrawlAccount;
		if (string.IsNullOrEmpty(crawlAccount))
		{
			e.IsValid = ValidateCredentials(sPSearchService.ProcessIdentity.Username, txtUserName.Text, txtPassword.Text);
		}
		else
		{
			e.IsValid = ValidateCredentials(crawlAccount, txtUserName.Text, txtPassword.Text);
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (IsProvisionParam())
		{
			BtnSubmit.Text = StringResourceManager.GetString(LocStringId.Provision);
		}
		if (base.IsPostBack)
		{
			if (m_isStandalone && radPredefinedAccount.Checked)
			{
				txtUserName.Text = string.Empty;
			}
		}
		else
		{
			pageTitle.Text = string.Format(pageTitle.Text, m_Server.Name);
			pageTitleArea.Text = string.Format(pageTitleArea.Text, m_Server.Name);
		}
	}

	protected void BtnSubmit_Click(object sender, EventArgs args)
	{
		if (!Page.IsValid)
		{
			return;
		}
		SPSearchService sPSearchService = m_searchServiceInstance.Service as SPSearchService;
		SPSearchJobDefinition sPSearchJobDefinition = SPSearchJobDefinition.GetSearchJobDefinition(sPSearchService);
		bool flag = false;
		if (sPSearchJobDefinition != null && !sPSearchJobDefinition.IsDisabled)
		{
			sPSearchJobDefinition.IsDisabled = true;
			sPSearchJobDefinition.Update();
			flag = true;
		}
		try
		{
			using SPLongOperation sPLongOperation = new SPLongOperation(this);
			sPLongOperation.Begin();
			bool flag2 = false;
			SPProcessIdentity processIdentity = sPSearchService.ProcessIdentity;
			if (m_isStandalone && radPredefinedAccountService.Checked)
			{
				IdentityType predefinedIdentityType = SearchAdminUtils.GetPredefinedIdentityType(ddlPredefinedAccountsService.SelectedValue);
				if (processIdentity.CurrentIdentityType != predefinedIdentityType)
				{
					flag2 = true;
					processIdentity.ManagedAccount = null;
					processIdentity.CurrentIdentityType = predefinedIdentityType;
					processIdentity.Update();
					sPSearchService.Update();
				}
			}
			else
			{
				AccountPickerAndLink accountPickerAndLink = (m_isStandalone ? standaloneSPSearchServiceAccountPicker : farmSPSearchServiceAccountPicker);
				string username = accountPickerAndLink.Picker.ManagedAccount.Username;
				if (processIdentity.CurrentIdentityType != IdentityType.SpecificUser || !string.Equals(processIdentity.Username, username, StringComparison.OrdinalIgnoreCase))
				{
					flag2 = true;
					processIdentity.CurrentIdentityType = IdentityType.SpecificUser;
					processIdentity.ManagedAccount = accountPickerAndLink.Picker.ManagedAccount;
					processIdentity.Update();
					sPSearchService.Update();
				}
			}
			if (m_isStandalone && radPredefinedAccount.Checked)
			{
				sPSearchService.CrawlAccount = null;
				sPSearchService.CrawlPassword = null;
			}
			else
			{
				string text = (m_isStandalone ? txtUserName : txtUserNameInFarm).Text.Trim();
				string text2 = (m_isStandalone ? txtPassword : txtPasswordInFarm).Text.Trim();
				if (!string.IsNullOrEmpty(text) && !string.IsNullOrEmpty(text2))
				{
					sPSearchService.CrawlAccount = text;
					sPSearchService.CrawlPassword = SearchAdminUtils.SecureStringFromString(text2);
				}
				else if (string.IsNullOrEmpty(text) && string.IsNullOrEmpty(text2))
				{
					sPSearchService.CrawlAccount = null;
					sPSearchService.CrawlPassword = null;
				}
			}
			sPSearchService.Update();
			EnsureDatabase();
			if (IsProvisionParam() || (flag2 && m_searchServiceInstance.Status == SPObjectStatus.Online))
			{
				if (SPServer.Local == m_searchServiceInstance.Server && SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin())
				{
					SPObjectStatus status = m_searchServiceInstance.Status;
					try
					{
						m_searchServiceInstance.Provision();
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1684633908u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The call to SPSearchServiceInstance.Provision (server '{0}') failed. Setting back to previous status '{1}'. {2}", m_searchServiceInstance.Server.Name, status.ToString(), ex.ToString());
						if (m_searchServiceInstance.Status != status)
						{
							try
							{
								m_searchServiceInstance.Status = status;
								m_searchServiceInstance.Update();
							}
							catch (Exception ex2)
							{
								ULS.SendTraceTag(1684633909u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to restore previous status on the SPSearchServiceInstance (server '{0}'). {1}", m_searchServiceInstance.Server.Name, ex2.ToString());
							}
						}
						throw ex;
					}
				}
				else
				{
					SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = new SPServiceInstanceJobDefinition(m_searchServiceInstance, provision: true);
					sPServiceInstanceJobDefinition.Update();
				}
			}
			if (flag2)
			{
				foreach (SPServiceInstance instance in sPSearchService.Instances)
				{
					SPSearchServiceInstance sPSearchServiceInstance = instance as SPSearchServiceInstance;
					if (sPSearchServiceInstance != null && sPSearchServiceInstance != m_searchServiceInstance && sPSearchServiceInstance.Status == SPObjectStatus.Online)
					{
						SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition2 = (SPServiceInstanceJobDefinition)sPSearchServiceInstance.Farm.GetObject(string.Format(CultureInfo.InvariantCulture, "job-service-instance-{0}", new object[1] { sPSearchServiceInstance.Id.ToString() }), sPSearchServiceInstance.Farm.TimerService.Id, typeof(SPServiceInstanceJobDefinition));
						if (sPServiceInstanceJobDefinition2 != null)
						{
							ULS.SendTraceTag(1684633910u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "A provisioning job for the SPSearchServiceInstance on server '{0}' already exists; skipping.", sPSearchServiceInstance.Server.Name);
							continue;
						}
						ULS.SendTraceTag(1684633911u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Creating provisioning job for the SPSearchServiceInstance on server '{0}'...", sPSearchServiceInstance.Server.Name);
						SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition3 = new SPServiceInstanceJobDefinition(sPSearchServiceInstance, provision: true);
						sPServiceInstanceJobDefinition3.Update(ensure: true);
					}
				}
			}
			sPSearchJobDefinition = SPSearchJobDefinition.GetSearchJobDefinition(sPSearchService);
			if (sPSearchJobDefinition == null)
			{
				sPSearchJobDefinition = new SPSearchJobDefinition(timerSchedulePicker.Schedule);
				sPSearchJobDefinition.Update(ensure: true);
			}
			else
			{
				sPSearchJobDefinition.Schedule = timerSchedulePicker.Schedule;
				sPSearchJobDefinition.IsDisabled = false;
				sPSearchJobDefinition.Update();
				flag = false;
			}
			sPLongOperation.End(PageToRedirectOnCancel, SPRedirectFlags.Static, Context, null);
		}
		finally
		{
			if (flag && sPSearchJobDefinition != null && sPSearchJobDefinition.IsDisabled)
			{
				sPSearchJobDefinition.IsDisabled = false;
				sPSearchJobDefinition.Update();
			}
		}
	}

	protected void ValidateSearchDatabase(object sender, ServerValidateEventArgs e)
	{
		string text = ValidateDatabase();
		e.IsValid = text == null;
		SearchDatabaseSection.DatabaseErrorMessage = text;
	}

	protected void ValidatePage(object sender, ServerValidateEventArgs e)
	{
		if (radPredefinedAccount.Checked)
		{
			IdentityType identityType = IdentityType.SpecificUser;
			if (radPredefinedAccountService.Checked)
			{
				identityType = SearchAdminUtils.GetPredefinedIdentityType(ddlPredefinedAccountsService.SelectedValue);
			}
			if (identityType == IdentityType.SpecificUser)
			{
				e.IsValid = false;
				pageValidator.ErrorMessage = StringResourceManager.GetString(LocStringId.SPSearch_BuiltinCrawlAccountRequiresBuiltinServiceAccount);
				return;
			}
			IdentityType predefinedIdentityType = SearchAdminUtils.GetPredefinedIdentityType(ddlPredefinedAccounts.SelectedValue);
			if (identityType != predefinedIdentityType)
			{
				e.IsValid = false;
				pageValidator.ErrorMessage = StringResourceManager.GetString(LocStringId.SPSearch_BuiltinCrawlAccountRequiresBuiltinServiceAccount);
				return;
			}
		}
		e.IsValid = true;
	}

	private bool IsProvisionParam()
	{
		string text = base.Request.QueryString["Provision"];
		if (text != null && text.Equals("1", StringComparison.OrdinalIgnoreCase))
		{
			return true;
		}
		return false;
	}

	private void PopulateAccount(SPProcessIdentity serviceProcIdentity, string username)
	{
		bool flag = serviceProcIdentity.CurrentIdentityType != IdentityType.SpecificUser;
		bool flag2 = string.IsNullOrEmpty(username);
		if (!flag2)
		{
			IdentityType identityType = SearchAdminUtils.GetIdentityType(username);
			flag2 = identityType != IdentityType.SpecificUser;
		}
		if (m_isStandalone)
		{
			radPredefinedAccount.Checked = flag2 && flag;
			txtUserName.Text = ((!flag2) ? username : (flag ? string.Empty : serviceProcIdentity.Username));
			txtPassword.Text = string.Empty;
		}
		else
		{
			txtUserNameInFarm.Text = ((!flag2) ? username : (flag ? string.Empty : serviceProcIdentity.Username));
			txtPasswordInFarm.Text = string.Empty;
		}
	}

	private void PopulateServiceAccount(SPProcessIdentity pi)
	{
		bool flag = pi != null && pi.CurrentIdentityType != IdentityType.SpecificUser;
		bool flag2 = pi != null && pi.CurrentIdentityType == IdentityType.SpecificUser;
		if (!m_isStandalone)
		{
			if (flag2)
			{
				SetSelectedUserName(farmSPSearchServiceAccountPicker, pi.Username);
			}
			else
			{
				SetSelectedUserName(farmSPSearchServiceAccountPicker, string.Empty);
			}
			return;
		}
		radPredefinedAccountService.Enabled = pi != null;
		radConfigurableAccountService.Enabled = pi != null;
		ddlPredefinedAccountsService.Enabled = flag;
		standaloneSPSearchServiceAccountPicker.Enabled = flag2;
		radPredefinedAccountService.Checked = flag;
		radConfigurableAccountService.Checked = flag2;
		if (flag2)
		{
			SetSelectedUserName(standaloneSPSearchServiceAccountPicker, pi.Username);
		}
		else
		{
			SetSelectedUserName(standaloneSPSearchServiceAccountPicker, string.Empty);
		}
		if (flag)
		{
			switch (pi.CurrentIdentityType)
			{
			case IdentityType.NetworkService:
				ddlPredefinedAccountsService.SelectedValue = "NetworkService";
				break;
			case IdentityType.LocalService:
				ddlPredefinedAccountsService.SelectedValue = "LocalService";
				break;
			default:
				ddlPredefinedAccountsService.SelectedIndex = 0;
				break;
			}
		}
		else
		{
			ddlPredefinedAccountsService.SelectedIndex = 0;
		}
		reqvalPredefinedAccountsService.Enabled = flag;
	}

	private void SetSelectedUserName(AccountPickerAndLink accountPicker, string username)
	{
		CheckAccountPickerArgument(accountPicker);
		if (string.IsNullOrEmpty(username))
		{
			return;
		}
		for (int i = 0; i < accountPicker.Picker.Items.Count; i++)
		{
			if (username.Equals(accountPicker.Picker.Items[i].Text, StringComparison.OrdinalIgnoreCase))
			{
				accountPicker.Picker.SelectedIndex = i;
				break;
			}
		}
	}

	private string ValidateDatabase()
	{
		string text = null;
		SPSearchDatabase searchDatabase = m_searchServiceInstance.SearchDatabase;
		if (searchDatabase != null && searchDatabase.Status == SPObjectStatus.Online && m_searchServiceInstance.Status == SPObjectStatus.Online)
		{
			if (!searchDatabase.Name.Equals(SearchDatabaseSection.DatabaseName, StringComparison.OrdinalIgnoreCase))
			{
				text = StringResourceManager.GetString(LocStringId.SPSearch_CannotChangeDatabaseName);
			}
			else
			{
				SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(searchDatabase.DatabaseConnectionString);
				if (!sqlConnectionStringBuilder.DataSource.Equals(SearchDatabaseSection.DatabaseServer, StringComparison.OrdinalIgnoreCase) && !searchDatabase.ServiceInstance.NormalizedDataSource.Equals(SearchDatabaseSection.DatabaseServer, StringComparison.OrdinalIgnoreCase))
				{
					text = StringResourceManager.GetString(LocStringId.SPSearch_CannotChangeDatabaseServer);
				}
			}
		}
		if (text == null && string.Equals(SearchDatabaseSection.DatabaseServer, SearchDatabaseSection.FailoverDatabaseServer, StringComparison.OrdinalIgnoreCase))
		{
			text = StringResourceManager.GetString(LocStringId.SPSearch_FailoverServerEqualToDatabaseServer);
		}
		return text;
	}

	private bool ValidateCredentials(string oldUsername, string account, string password)
	{
		account = account.Trim();
		password = password.Trim();
		if (!string.IsNullOrEmpty(account) && (!account.Equals(oldUsername, StringComparison.OrdinalIgnoreCase) || !string.IsNullOrEmpty(password)))
		{
			if (string.IsNullOrEmpty(password))
			{
				return false;
			}
			try
			{
				return SearchAdminUtils.IsValidUserLogon(account, SPSecureString.FromString(password));
			}
			catch (IdentityNotMappedException)
			{
				return false;
			}
		}
		return true;
	}

	private void EnsureDatabase()
	{
		SPSearchDatabase searchDatabase = m_searchServiceInstance.SearchDatabase;
		if (searchDatabase != null)
		{
			SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(searchDatabase.DatabaseConnectionString);
			if (sqlConnectionStringBuilder.ConnectionString.StartsWith(SearchDatabaseSection.ConnectionString, StringComparison.OrdinalIgnoreCase) || searchDatabase.DatabaseConnectionString.Equals(SearchDatabaseSection.ConnectionString, StringComparison.OrdinalIgnoreCase))
			{
				return;
			}
			if (searchDatabase.Name.Equals(SearchDatabaseSection.DatabaseName, StringComparison.OrdinalIgnoreCase) && searchDatabase.ServiceInstance.NormalizedDataSource.Equals(SearchDatabaseSection.DatabaseServer, StringComparison.OrdinalIgnoreCase))
			{
				searchDatabase.Username = SearchDatabaseSection.DatabaseUserName;
				searchDatabase.Password = SearchDatabaseSection.DatabasePassword;
				searchDatabase.Update();
				return;
			}
			m_searchServiceInstance.SearchDatabase = null;
			m_searchServiceInstance.Update();
			searchDatabase.Delete();
			searchDatabase = null;
		}
		bool flag = false;
		SPSearchDatabase sPSearchDatabase = null;
		try
		{
			sPSearchDatabase = SPSearchDatabase.Create(new SqlConnectionStringBuilder(SearchDatabaseSection.ConnectionString));
			sPSearchDatabase.Provision();
			flag = true;
			m_searchServiceInstance.SearchDatabase = sPSearchDatabase;
			if (sPSearchDatabase.FailoverServiceInstance == null || !string.Equals(sPSearchDatabase.FailoverServiceInstance.NormalizedDataSource, SearchDatabaseSection.FailoverDatabaseServer, StringComparison.OrdinalIgnoreCase))
			{
				m_searchServiceInstance.SearchDatabase.AddFailoverServiceInstance(SearchDatabaseSection.FailoverDatabaseServer);
			}
			m_searchServiceInstance.Update();
		}
		catch
		{
			if (flag && sPSearchDatabase != null)
			{
				try
				{
					ULS.SendTraceTag(1684633912u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Rolling back the creation of the WSS Search database '{0}'.", sPSearchDatabase.Name);
					sPSearchDatabase.Delete();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1684633913u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search database rollback failed with the following error. This may be expected if the database was an existing, clean database. {0}", ex.ToString());
				}
			}
			throw;
		}
	}
}
