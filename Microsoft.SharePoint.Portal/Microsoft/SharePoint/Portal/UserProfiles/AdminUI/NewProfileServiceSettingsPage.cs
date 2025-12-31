using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.UserProfiles.AdminUI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class NewProfileServiceSettingsPage : Page
{
	private const string kNoHtmlFieldsGuid = "noguid";

	protected ContentDatabaseSection dbSection_Profile;

	protected ContentDatabaseSection dbSection_Synchronization;

	protected ContentDatabaseSection dbSection_SocialTagging;

	protected IisWebServiceApplicationPoolSection appPoolSection;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtBoxServiceName;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtBoxMySiteLocation;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormCustomValidator vdtPersonalSite;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormTextBox txtBoxMySiteManagedPath;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtn_UserName_NoResolve;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtn_UserName_Resolve;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtn_DomainAndUserName;

	protected Microsoft.SharePoint.WebControls.InputFormSection mysiteLocationSection;

	protected Microsoft.SharePoint.WebControls.InputFormSection mysiteManagedPathSection;

	protected Microsoft.SharePoint.WebControls.InputFormSection mysiteNameFormatSection;

	protected Microsoft.SharePoint.WebControls.InputFormSection proxyGroupSection;

	protected DropDownList defaultProxyGroupDropDown;

	private SPSite m_siteMySiteHost;

	private int m_nMySiteNameFormat;

	protected SPServiceInstanceDependencyCollection m_serviceInstanceCollection;

	private SPDatabaseParameters m_profileDatabaseParameters;

	private SPDatabaseParameters m_synchronizationDatabaseParameters;

	private SPDatabaseParameters m_socialDatabaseParameters;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtn_YammerSwitch_On;

	protected Microsoft.SharePoint.Portal.WebControls.InputFormRadioButton rbtn_YammerSwitch_Off;

	private string serviceAppId;

	protected Label LabelErrorMessage;

	internal UserProfileApplication m_UserProfileApplication;

	protected StringValue PageTitle1;

	protected StringValue PageHeader1;

	private PageEditMode PageMode
	{
		get
		{
			if (string.IsNullOrEmpty(ServiceAppId))
			{
				return PageEditMode.Create;
			}
			return PageEditMode.Edit;
		}
	}

	protected string ServiceAppId
	{
		get
		{
			if (string.IsNullOrEmpty(serviceAppId))
			{
				serviceAppId = Page.Request["ApplicationID"];
				if (!string.IsNullOrEmpty(serviceAppId))
				{
					serviceAppId = serviceAppId.Trim();
				}
			}
			return serviceAppId;
		}
	}

	internal UserProfileApplication CurrentUserProfileServiceApplication
	{
		get
		{
			if (null == m_UserProfileApplication)
			{
				Microsoft.Office.Server.Administration.UserProfileService value = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
				Guid guid = new Guid(ServiceAppId);
				foreach (UserProfileApplication application in value.Applications)
				{
					if (guid == application.Id)
					{
						m_UserProfileApplication = application;
						break;
					}
				}
			}
			return m_UserProfileApplication;
		}
	}

	internal Guid CurrentUserProfileServiceApplicationPartitionId
	{
		get
		{
			UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(CurrentUserProfileServiceApplication);
			Guid subscriptionID = SPServiceContext.Current.SiteSubscriptionId;
			Guid rawPartitionID = proxy.GetRawPartitionID(subscriptionID);
			SPPartitionOptions partitionOptions = SPServiceApplicationUtilities.GetPartitionOptions(CurrentUserProfileServiceApplication);
			if (SPPartitionOptions.UniquePartitionPerSubscription == partitionOptions && SPContext.Current.Site.WebApplication.IsAdministrationWebApplication)
			{
				return rawPartitionID;
			}
			return SPServiceApplicationUtilities.ResolvePartitionId(CurrentUserProfileServiceApplication, rawPartitionID);
		}
	}

	public NewProfileServiceSettingsPage()
	{
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		rbtn_UserName_NoResolve.Checked = true;
		rbtn_YammerSwitch_Off.Checked = true;
		rbtn_YammerSwitch_On.Checked = false;
		if (PageMode == PageEditMode.Edit && CurrentUserProfileServiceApplication != null && CurrentUserProfileServiceApplication.YammerEnabled)
		{
			rbtn_YammerSwitch_Off.Checked = false;
			rbtn_YammerSwitch_On.Checked = true;
		}
		((DialogMaster)Page.Master).OkButton.Click += OnOkButtonClick;
	}

	protected void OnOkButtonClick(object sender, EventArgs e)
	{
		string text = txtBoxMySiteLocation.Text;
		if (!string.IsNullOrEmpty(text))
		{
			if (rbtn_UserName_NoResolve.Checked)
			{
				m_nMySiteNameFormat = 1;
			}
			else if (rbtn_UserName_Resolve.Checked)
			{
				m_nMySiteNameFormat = 2;
			}
			else
			{
				if (!rbtn_DomainAndUserName.Checked)
				{
					throw new Exception(StringResourceManager.GetString(LocStringId.Exception_PersonalSites_aspx_cs0));
				}
				m_nMySiteNameFormat = 3;
			}
			if (m_nMySiteNameFormat < 1 || m_nMySiteNameFormat > 3)
			{
				throw new Exception(StringResourceManager.GetString(LocStringId.Exception_PersonalSites_aspx_cs1));
			}
		}
		Validate();
		if (base.IsValid)
		{
			((DialogMaster)Page.Master).OkButton.Visible = false;
			if (PageMode == PageEditMode.Create)
			{
				DoCreateApplication();
			}
			else
			{
				UpdateApplication();
			}
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (PageMode == PageEditMode.Edit)
		{
			PageTitle1.LocId = LocStringId.UpdateProfileService_PageTitle_Text;
			PageHeader1.LocId = LocStringId.UpdateProfileService_PageTitle_Description;
		}
		if (!Page.IsPostBack)
		{
			InitializeUIControls();
		}
	}

	private void InitializeUIControls()
	{
		ShowHideDefaultProxyGroupDropDown();
		if (PageMode == PageEditMode.Create)
		{
			((DialogMaster)Page.Master).OkButton.Text = StringResourceManager.GetString(LocStringId.CreateNewProfileService_Button_Text);
			dbSection_Profile.DatabaseName = "Profile DB";
			dbSection_Profile.Description = StringResourceManager.GetString(LocStringId.CreateNewProfileService_ProfileDB_Description);
			dbSection_Synchronization.DatabaseName = "Sync_" + Guid.NewGuid().ToString() + " DB";
			dbSection_Synchronization.Description = StringResourceManager.GetString(LocStringId.CreateNewProfileService_SynchronizationDB_Description);
			dbSection_Synchronization.DisplayMode = ContentDatabaseSectionMode.Disabled;
			dbSection_SocialTagging.DatabaseName = "Social DB";
			dbSection_SocialTagging.Description = StringResourceManager.GetString(LocStringId.CreateNewProfileService_SocialTaggingDB_Description);
			txtBoxMySiteManagedPath.Text = StringResourceManager.GetString(LocStringId.CreateNewProfileService_DefaultMySiteManagedPath);
			return;
		}
		UserProfileApplication currentUserProfileServiceApplication = CurrentUserProfileServiceApplication;
		txtBoxServiceName.Text = currentUserProfileServiceApplication.Name;
		appPoolSection.SetSelectedApplicationPool(currentUserProfileServiceApplication.ApplicationPool);
		dbSection_Profile.ConnectionString = currentUserProfileServiceApplication.ProfileDatabase.DatabaseConnectionString;
		dbSection_Profile.FailoverDatabaseServer = ((currentUserProfileServiceApplication.ProfileDatabase.FailoverServer != null) ? currentUserProfileServiceApplication.ProfileDatabase.FailoverServer.Name : string.Empty);
		dbSection_Profile.DisplayMode = ContentDatabaseSectionMode.AuthenticationEdit;
		dbSection_Synchronization.ConnectionString = currentUserProfileServiceApplication.SynchronizationDatabase.DatabaseConnectionString;
		dbSection_Synchronization.FailoverDatabaseServer = ((currentUserProfileServiceApplication.SynchronizationDatabase.FailoverServer != null) ? currentUserProfileServiceApplication.SynchronizationDatabase.FailoverServer.Name : string.Empty);
		dbSection_Synchronization.DisplayMode = ContentDatabaseSectionMode.AuthenticationEdit;
		dbSection_SocialTagging.ConnectionString = currentUserProfileServiceApplication.SocialDatabase.DatabaseConnectionString;
		dbSection_SocialTagging.FailoverDatabaseServer = ((currentUserProfileServiceApplication.SocialDatabase.FailoverServer != null) ? currentUserProfileServiceApplication.SocialDatabase.FailoverServer.Name : string.Empty);
		dbSection_SocialTagging.DisplayMode = ContentDatabaseSectionMode.AuthenticationEdit;
		proxyGroupSection.Visible = false;
		SPPartitionOptions partitionOptions = SPServiceApplicationUtilities.GetPartitionOptions(CurrentUserProfileServiceApplication);
		if (partitionOptions == SPPartitionOptions.UniquePartitionPerSubscription)
		{
			mysiteLocationSection.Visible = false;
			mysiteManagedPathSection.Visible = false;
			mysiteNameFormatSection.Visible = false;
			return;
		}
		try
		{
			txtBoxMySiteLocation.Text = currentUserProfileServiceApplication.GetMySitePortalUrl(SPUrlZone.Default);
			txtBoxMySiteLocation.Enabled = false;
			PersonalSiteConfiguration personalSiteConfiguration = new PersonalSiteConfiguration(currentUserProfileServiceApplication, CurrentUserProfileServiceApplicationPartitionId);
			txtBoxMySiteManagedPath.Text = personalSiteConfiguration.PersonalSiteInclusion;
			txtBoxMySiteManagedPath.Enabled = false;
			rbtn_UserName_NoResolve.Checked = personalSiteConfiguration.PersonalSiteFormat == SiteNameFormat.Username_CollisionError;
			rbtn_DomainAndUserName.Enabled = false;
			rbtn_UserName_Resolve.Checked = personalSiteConfiguration.PersonalSiteFormat == SiteNameFormat.Username_CollisionDomain;
			rbtn_UserName_NoResolve.Enabled = false;
			rbtn_DomainAndUserName.Checked = personalSiteConfiguration.PersonalSiteFormat == SiteNameFormat.Domain_Username;
			rbtn_UserName_Resolve.Enabled = false;
		}
		catch (Exception)
		{
			mysiteLocationSection.Visible = false;
			mysiteManagedPathSection.Visible = false;
			mysiteNameFormatSection.Visible = false;
		}
	}

	protected void ValidateProfileDatabase(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		m_profileDatabaseParameters = SPDatabaseParameters.CreateParameters(dbSection_Profile.DatabaseName, dbSection_Profile.DatabaseServer, dbSection_Profile.UseWindowsAuthentication ? null : dbSection_Profile.DatabaseUserName, dbSection_Profile.UseWindowsAuthentication ? null : dbSection_Profile.DatabasePassword, dbSection_Profile.FailoverDatabaseServer, SPDatabaseParameterOptions.None);
		if (PageMode == PageEditMode.Create)
		{
			m_profileDatabaseParameters.Validate(SPDatabaseValidation.None);
		}
		else if (DatabaseCredentialsChanged(m_profileDatabaseParameters, CurrentUserProfileServiceApplication.ProfileDatabase))
		{
			m_profileDatabaseParameters.Validate(SPDatabaseValidation.AttachExisting);
		}
		else
		{
			m_profileDatabaseParameters = null;
		}
	}

	protected void ValidateSynchronizationDatabase(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		ContentDatabaseSection contentDatabaseSection = sender as ContentDatabaseSection;
		if (string.IsNullOrEmpty(dbSection_Synchronization.DatabaseName) || dbSection_Synchronization.DatabaseName.CompareTo(Encoding.ASCII.GetString(Encoding.ASCII.GetBytes(dbSection_Synchronization.DatabaseName))) != 0)
		{
			e.IsValid = false;
			contentDatabaseSection.DatabaseErrorMessage = StringResourceManager.GetString(LocStringId.ServerAdminValidator_SqlDatabaseName_Invalid);
			return;
		}
		m_synchronizationDatabaseParameters = SPDatabaseParameters.CreateParameters(dbSection_Synchronization.DatabaseName, dbSection_Synchronization.DatabaseServer, dbSection_Synchronization.UseWindowsAuthentication ? null : dbSection_Synchronization.DatabaseUserName, dbSection_Synchronization.UseWindowsAuthentication ? null : dbSection_Synchronization.DatabasePassword, dbSection_Synchronization.FailoverDatabaseServer, SPDatabaseParameterOptions.None);
		if (PageMode == PageEditMode.Create)
		{
			m_synchronizationDatabaseParameters.Validate(SPDatabaseValidation.None);
			string databaseName = dbSection_Profile.DatabaseName;
			string databaseName2 = dbSection_Synchronization.DatabaseName;
			if (databaseName.Equals(databaseName2, StringComparison.OrdinalIgnoreCase))
			{
				e.IsValid = false;
				contentDatabaseSection.DatabaseErrorMessage = StringResourceManager.GetString(LocStringId.CreateNewProfileService_PageInValid_SameDBNames);
			}
			else
			{
				e.IsValid = true;
			}
		}
		else if (DatabaseCredentialsChanged(m_synchronizationDatabaseParameters, CurrentUserProfileServiceApplication.SynchronizationDatabase))
		{
			m_synchronizationDatabaseParameters.Validate(SPDatabaseValidation.AttachExisting);
		}
		else
		{
			m_synchronizationDatabaseParameters = null;
		}
	}

	protected void ValidateSocialTaggingDatabase(object sender, ServerValidateEventArgs e)
	{
		if (e == null)
		{
			throw new ArgumentNullException("e");
		}
		m_socialDatabaseParameters = SPDatabaseParameters.CreateParameters(dbSection_SocialTagging.DatabaseName, dbSection_SocialTagging.DatabaseServer, dbSection_SocialTagging.UseWindowsAuthentication ? null : dbSection_SocialTagging.DatabaseUserName, dbSection_SocialTagging.UseWindowsAuthentication ? null : dbSection_SocialTagging.DatabasePassword, dbSection_SocialTagging.FailoverDatabaseServer, SPDatabaseParameterOptions.None);
		if (PageMode == PageEditMode.Create)
		{
			m_socialDatabaseParameters.Validate(SPDatabaseValidation.None);
			string databaseName = dbSection_Profile.DatabaseName;
			string databaseName2 = dbSection_Synchronization.DatabaseName;
			string databaseName3 = dbSection_SocialTagging.DatabaseName;
			if (databaseName.Equals(databaseName3, StringComparison.OrdinalIgnoreCase) || databaseName2.Equals(databaseName3, StringComparison.OrdinalIgnoreCase))
			{
				e.IsValid = false;
				ContentDatabaseSection contentDatabaseSection = sender as ContentDatabaseSection;
				contentDatabaseSection.DatabaseErrorMessage = StringResourceManager.GetString(LocStringId.CreateNewProfileService_PageInValid_SameDBNames);
			}
			else
			{
				e.IsValid = true;
			}
		}
		else if (DatabaseCredentialsChanged(m_socialDatabaseParameters, CurrentUserProfileServiceApplication.SocialDatabase))
		{
			m_socialDatabaseParameters.Validate(SPDatabaseValidation.AttachExisting);
		}
		else
		{
			m_socialDatabaseParameters = null;
		}
	}

	private static bool DatabaseCredentialsChanged(SPDatabaseParameters parameters, SPDatabase database)
	{
		if (!(parameters.Username != database.Username))
		{
			if (parameters.Username != null && !string.IsNullOrEmpty(parameters.Password))
			{
				return parameters.Password != database.Password;
			}
			return false;
		}
		return true;
	}

	private void ShowHideDefaultProxyGroupDropDown()
	{
		defaultProxyGroupDropDown.Enabled = false;
		SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = SPServiceApplicationProxyGroup.Default;
		IEnumerator enumerator = sPServiceApplicationProxyGroup.Proxies.GetEnumerator();
		if (enumerator.Current == null)
		{
			defaultProxyGroupDropDown.Enabled = true;
			defaultProxyGroupDropDown.SelectedIndex = 0;
		}
	}

	protected void DoCreateApplication()
	{
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentCulture);
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		Microsoft.Office.Server.Administration.UserProfileService value = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
		using SPLongOperation sPLongOperation = new SPLongOperation(this);
		sPLongOperation.LeadingHTML = StringResourceManager.GetString(LocStringId.CreateNewProfileService_Text_PleaseWait);
		sPLongOperation.Begin();
		string text = txtBoxServiceName.Text;
		SPIisWebServiceApplicationPool orCreateApplicationPool = appPoolSection.GetOrCreateApplicationPool();
		UserProfileApplication userProfileApplication = UserProfileApplication.Create(text, value, orCreateApplicationPool, m_profileDatabaseParameters, m_synchronizationDatabaseParameters, m_socialDatabaseParameters, SPPartitionOptions.UnPartitioned, null);
		UpdateYammerSwitch(userProfileApplication);
		userProfileApplication.Update();
		userProfileApplication.Provision();
		SetupMySite(userProfileApplication);
		UserProfileApplicationProxy userProfileApplicationProxy = (UserProfileApplicationProxy)value.CreateProxy(text, userProfileApplication, null);
		userProfileApplicationProxy.Update();
		if (defaultProxyGroupDropDown.Enabled && defaultProxyGroupDropDown.SelectedIndex == 0)
		{
			SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = SPServiceApplicationProxyGroup.Default;
			sPServiceApplicationProxyGroup.Add(userProfileApplicationProxy);
			sPServiceApplicationProxyGroup.Update();
		}
		userProfileApplicationProxy.Provision();
		string strRedirectPage = context.TransitionToNextPage(redirect: false);
		sPLongOperation.End(strRedirectPage);
	}

	protected void UpdateApplication()
	{
		SPScenarioContext context = SPScenarioContext.GetContext(this, CultureInfo.CurrentCulture);
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
		using SPLongOperation sPLongOperation = new SPLongOperation(this);
		sPLongOperation.LeadingHTML = StringResourceManager.GetString(LocStringId.UpdateProfileService_Text_PleaseWait);
		sPLongOperation.Begin();
		string text = txtBoxServiceName.Text;
		SPIisWebServiceApplicationPool orCreateApplicationPool = appPoolSection.GetOrCreateApplicationPool();
		UserProfileApplication currentUserProfileServiceApplication = CurrentUserProfileServiceApplication;
		currentUserProfileServiceApplication.Update(text, orCreateApplicationPool, string.Empty, m_profileDatabaseParameters, m_synchronizationDatabaseParameters, m_socialDatabaseParameters);
		if (UpdateYammerSwitch(CurrentUserProfileServiceApplication))
		{
			CurrentUserProfileServiceApplication.Update();
			if (UserProfileServiceProxy.ServiceProxy != null)
			{
				foreach (UserProfileApplicationProxy applicationProxy in UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
				{
					if (applicationProxy != null && applicationProxy.Id == CurrentUserProfileServiceApplication.Id)
					{
						applicationProxy.ClearCachedProfileProperties();
					}
				}
			}
		}
		string strRedirectPage = context.TransitionToNextPage(redirect: false) + "&EditPage=true";
		sPLongOperation.End(strRedirectPage);
	}

	private bool UpdateYammerSwitch(UserProfileApplication upa)
	{
		bool result = false;
		if (upa != null)
		{
			if (rbtn_YammerSwitch_On.Checked && !upa.YammerEnabled)
			{
				upa.YammerEnabled = true;
				result = true;
			}
			else if (rbtn_YammerSwitch_Off.Checked && upa.YammerEnabled)
			{
				upa.YammerEnabled = false;
				result = true;
			}
		}
		return result;
	}

	private void SetupMySite(UserProfileApplication userProfileApplication)
	{
		if (!(null == userProfileApplication) && !string.IsNullOrEmpty(txtBoxMySiteLocation.Text))
		{
			string text = txtBoxMySiteManagedPath.Text;
			m_siteMySiteHost = new SPSite(txtBoxMySiteLocation.Text);
			userProfileApplication.SetMySiteHost(m_siteMySiteHost, text, (SiteNameFormat)m_nMySiteNameFormat);
			userProfileApplication.Update();
		}
	}

	private void FillListOfAvailableMachineInstances()
	{
		Microsoft.Office.Server.Administration.UserProfileService value = SPFarm.Local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>();
		if (null != value)
		{
			m_serviceInstanceCollection = value.Instances;
		}
	}

	protected void ValidateMySiteHostURL(object sender, ServerValidateEventArgs args)
	{
		if (args == null)
		{
			throw new ArgumentNullException("args");
		}
		args.IsValid = true;
		if (PageMode == PageEditMode.Create && !string.IsNullOrEmpty(txtBoxMySiteLocation.Text))
		{
			args.IsValid = SPSite.Exists(new Uri(txtBoxMySiteLocation.Text));
		}
	}
}
