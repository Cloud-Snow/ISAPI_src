using System;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Threading;
using Microsoft.Ceres.Flighting;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Search.Administration;

[Guid("CF479671-2025-4de7-B2F4-BC148FD78C6A")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPSearchServiceInstance : SPWindowsServiceInstance, IBackupRestore
{
	private const string SPSearchName = "SPSearchName";

	private const double IndexSizeUpdateMargin = 1.1;

	private const double IndexSizeMergeMargin = 1.2;

	private const long IndexSizeCrawlMargin = 31457280L;

	[Persisted]
	private Guid m_ApplicationGuid;

	[Persisted]
	private string m_DefaultIndexLocation;

	[Persisted]
	private SPSearchDatabase m_Database;

	[Persisted]
	private SPSearchDatabase m_SearchSettingsDatabase;

	[Persisted]
	private uint m_NonAdminStartAddressCount;

	[Persisted]
	internal long lastFarmAdminCredentialsVersion = -1L;

	[Persisted]
	private long m_IndexSize;

	[Persisted]
	private ProxyType proxyType;

	[Persisted]
	private Uri proxyServer;

	[Persisted]
	private bool proxyBypassLocal = true;

	[Persisted]
	private string[] proxyBypassAddresses = new string[0];

	private SPGathererApplication m_GathererApplication;

	private WebProxy proxy;

	private bool ProxyTypeChanged;

	public override string TypeName => StringResourceManager.GetString(IsDedicatedHelpSearch ? LocStringId.SPSearchService_DedicatedHelp_TypeName_Text : LocStringId.SPSearchService_TypeName_Text);

	public override string DisplayName => Description;

	public override string Description => StringResourceManager.GetString(IsDedicatedHelpSearch ? LocStringId.SPSearchService_DedicatedHelp_Description_Text : LocStringId.SPSearchServiceInstance_Description_Text);

	public override SPActionLink ManageLink => new SPActionLink(GetServiceInstanceUrl());

	public override SPActionLink ProvisionLink => new SPActionLink(GetServiceInstanceUrl() + "&Provision=1");

	public override SPActionLink UnprovisionLink => new SPActionLink(SPActionLinkType.ObjectModel, string.Empty, StringResourceManager.GetString(LocStringId.SPSearchService_DisablePromptMessage_Text));

	public ProxyType ProxyType
	{
		get
		{
			return proxyType;
		}
		set
		{
			if (!Enum.IsDefined(typeof(ProxyType), value))
			{
				throw new InvalidEnumArgumentException("ProxyType", (int)value, typeof(ProxyType));
			}
			if (proxyType != value)
			{
				proxyType = value;
				ProxyTypeChanged = true;
			}
		}
	}

	public WebProxy WebProxy
	{
		get
		{
			if (proxy == null)
			{
				proxy = new WebProxy(proxyServer, proxyBypassLocal, proxyBypassAddresses);
			}
			return proxy;
		}
	}

	public string IndexLocation => ((!IsConfigurationOnline) ? SearchAdminUtils.GetStringProperty(this, "indexLocation") : SearchAdminUtils.GetStringProperty(SearchDatabase.SqlSession, "indexLocation"))?.Trim();

	protected override bool ProvisionAutoStart => false;

	protected override bool ProvisionUpdateStatus => false;

	internal string ApplicationName => m_ApplicationGuid.ToString();

	internal static SPSearchServiceInstance Local => SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();

	internal uint NonAdminStartAddressCount
	{
		get
		{
			return m_NonAdminStartAddressCount;
		}
		set
		{
			m_NonAdminStartAddressCount = value;
		}
	}

	internal string DefaultIndexLocation
	{
		get
		{
			if (string.IsNullOrEmpty(m_DefaultIndexLocation))
			{
				if (SPServer.Local == null)
				{
					throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
				}
				if (SPServer.Local != base.Server)
				{
					throw new InvalidOperationException(string.Format(StringResourceManager.GetString(LocStringId.IncorrectServer), base.Server.Name));
				}
				string text = (m_DefaultIndexLocation = SearchAdminUtils.DefaultInstallationIndexLocation);
				ULS.SendTraceTag(1684761655u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Setting SPSearchServiceInstance.DefaultIndexLocation to '{0}'.", text);
			}
			return m_DefaultIndexLocation;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentNullException("DefaultIndexLocation");
			}
			if (SPServer.Local == null)
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
			}
			if (SPServer.Local != base.Server)
			{
				throw new InvalidOperationException(string.Format(StringResourceManager.GetString(LocStringId.IncorrectServer), base.Server.Name));
			}
			SearchAdminUtils.ValidateApplicationPath(value, int.Parse("60000000"));
			ULS.SendTraceTag(1684761656u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Setting SPSearchServiceInstance.DefaultIndexLocation to '{0}'.", value);
			m_DefaultIndexLocation = value;
		}
	}

	internal long IndexSize => m_IndexSize;

	internal string OptimizedQueryServerName
	{
		get
		{
			if (SPServer.Local == base.Server)
			{
				return ".";
			}
			return base.Server.Address;
		}
	}

	internal bool DiacriticSensitive => SearchAdminUtils.GetBoolProperty(this, "diacriticSensitive");

	internal SPSearchServiceInstance[] QueryServiceInstances => new SPSearchServiceInstance[1] { (base.Status == SPObjectStatus.Online) ? this : null };

	internal SPSearchServiceInstance SearchServiceInstance => this;

	public SPSearchDatabase SearchDatabase
	{
		get
		{
			return m_Database;
		}
		set
		{
			m_Database = value;
		}
	}

	internal SPSearchDatabase SearchAdminDatabase
	{
		get
		{
			return SearchDatabase;
		}
		set
		{
			SearchDatabase = value;
		}
	}

	internal string SearchDataConnectionString
	{
		get
		{
			if (SearchDatabase == null)
			{
				return null;
			}
			return SearchDatabase.DatabaseConnectionString;
		}
	}

	internal string SearchDatabaseConnectionString => SearchDataConnectionString;

	internal string SearchAdminDatabaseConnectionString => SearchDataConnectionString;

	internal SPSearchDatabase SearchSettingsDatabase
	{
		get
		{
			return m_SearchSettingsDatabase;
		}
		set
		{
			m_SearchSettingsDatabase = value;
		}
	}

	internal SqlSession SearchSettingsStoreSqlSession
	{
		get
		{
			if (VariantConfiguration.IsFeatureEnabled(ExpFeatureId.SearchSettingsDatabase))
			{
				return SearchSettingsDatabase.SqlSession;
			}
			return SearchAdminDatabase.SqlSession;
		}
	}

	internal string SearchGathererDatabaseConnectionString => SearchDataConnectionString;

	internal SPGathererApplication GathererApplication
	{
		get
		{
			if (m_GathererApplication == null)
			{
				m_GathererApplication = new SPGathererApplication(this);
			}
			return m_GathererApplication;
		}
	}

	internal bool IsConfigurationOnline
	{
		get
		{
			if (SearchDatabase != null && SearchDatabase.Status == SPObjectStatus.Online)
			{
				return true;
			}
			return false;
		}
	}

	private SPSearchService SearchService => base.Service as SPSearchService;

	private bool IsDedicatedHelpSearch
	{
		get
		{
			if (NonAdminStartAddressCount == 0)
			{
				SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
				if (local != null)
				{
					foreach (SPContentDatabase contentDatabase in local.ContentDatabases)
					{
						SPSearchServiceInstance sPSearchServiceInstance = contentDatabase.SearchServiceInstance as SPSearchServiceInstance;
						if (sPSearchServiceInstance == this)
						{
							return true;
						}
					}
				}
			}
			return false;
		}
	}

	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	ulong IBackupRestore.DiskSizeRequired => (ulong)IndexSize;

	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	bool IBackupRestore.CanRenameOnRestore => true;

	string IBackupRestore.Name
	{
		get
		{
			return StringResourceManager.GetString(LocStringId.SPSearchServiceInstance_BR_Name_Text);
		}
		set
		{
		}
	}

	public SPSearchServiceInstance()
	{
	}

	public SPSearchServiceInstance(SPServer server, SPWindowsService service)
		: this(string.Empty, server, service)
	{
	}

	public SPSearchServiceInstance(string name, SPServer server, SPService service)
		: this(name, server, service as SPWindowsService)
	{
	}

	public SPSearchServiceInstance(string name, SPServer server, SPWindowsService service)
		: base(string.Empty, server, service)
	{
		if (null == server)
		{
			throw new ArgumentNullException("server");
		}
		if (null == service)
		{
			throw new ArgumentNullException("service");
		}
		if (!string.IsNullOrEmpty(name))
		{
			throw new ArgumentOutOfRangeException("name", name, string.Empty);
		}
		if (typeof(SPSearchService) != service.GetType())
		{
			throw new ArgumentException("service");
		}
		m_ApplicationGuid = Guid.NewGuid();
	}

	public void PauseBackgroundActivity()
	{
		PauseSearchApplication(128);
	}

	public void ResumeBackgroundActivity()
	{
		ResumeSearchApplication(128);
	}

	internal void UpdateIndexLocation(string indexLocation)
	{
		if (indexLocation == null || indexLocation.Trim().Length == 0)
		{
			throw new ArgumentNullException("indexLocation");
		}
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
		}
		if (SPServer.Local != base.Server)
		{
			ULS.SendTraceTag(1684761657u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Bailing out of UpdateIndexLocation b/c it must be run on server '{0}'.", base.Server.Name);
			throw new InvalidOperationException(string.Format(StringResourceManager.GetString(LocStringId.IncorrectServer), base.Server.Name));
		}
		indexLocation = indexLocation.Trim();
		string indexLocation2 = IndexLocation;
		ULS.SendTraceTag(1684761904u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search index move: Changing index location from '{0}' to '{1}'.", indexLocation2, indexLocation);
		if (string.IsNullOrEmpty(indexLocation2) == string.IsNullOrEmpty(indexLocation) && (string.IsNullOrEmpty(indexLocation2) || indexLocation2.Equals(indexLocation, StringComparison.OrdinalIgnoreCase)))
		{
			return;
		}
		ULS.SendTraceTag(1684761905u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search index move: Index location changed to '{0}'.", indexLocation);
		bool flag = false;
		if (GathererApplication.ApplicationObject != null && GathererApplication.ApplicationObject.IsMounted)
		{
			flag = true;
			ULS.SendTraceTag(1684761906u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search index move: Dismounting gatherer application...");
			GathererApplication.ApplicationsObject.Dismount(ApplicationName);
		}
		bool flag2 = false;
		if (!string.IsNullOrEmpty(indexLocation2))
		{
			try
			{
				if (SearchAdminUtils.CopyIndexFiles(this, ApplicationName, indexLocation2, indexLocation))
				{
					flag2 = true;
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1684761907u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search: Failed to copy index. {0}", ex.ToString());
				if (flag)
				{
					try
					{
						ULS.SendTraceTag(1684761908u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search index move: Mounting gatherer application...");
						GathererApplication.ApplicationsObject.Mount(ApplicationName);
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(1684761909u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search failed to Mount gatherer application. {0}", ex2.ToString());
					}
				}
				throw;
			}
		}
		SearchAdminUtils.SetStringProperty(SearchDatabase.SqlSession, "indexLocation", indexLocation);
		if (flag2)
		{
			Synchronize(installGathererApplication: true);
		}
		else if (flag)
		{
			ULS.SendTraceTag(1684761910u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search index move: Mounting gatherer application...");
			GathererApplication.ApplicationsObject.Mount(ApplicationName);
		}
	}

	internal void PauseSearchApplication(int reasons)
	{
		if (SearchDatabase == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.PauseResume_SearchDatabaseIsNull));
		}
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetStatusChangeRequest"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@HaveResetRequest", SqlDbType.Int).Value = 0;
			sqlCommand.Parameters.Add("@HavePauseRequest", SqlDbType.Int).Value = 1;
			sqlCommand.Parameters.Add("@Reason", SqlDbType.Int).Value = reasons;
			while (true)
			{
				SearchDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
				if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
				{
					Thread.Sleep(30000);
					continue;
				}
				break;
			}
		}
		using SqlCommand sqlCommand2 = new SqlCommand("dbo.proc_MSS_CheckIfStatusChangeComplete");
		sqlCommand2.CommandType = CommandType.StoredProcedure;
		sqlCommand2.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand2.Parameters.Add("@CheckIfResetDone", SqlDbType.Int).Value = 0;
		sqlCommand2.Parameters.Add("@CheckIfPauseDone", SqlDbType.Int).Value = 1;
		sqlCommand2.Parameters.Add("@CheckIfResumeDone", SqlDbType.Int).Value = 0;
		sqlCommand2.Parameters.Add("@Reason", SqlDbType.Int).Value = 0;
		while (true)
		{
			SearchDatabase.SqlSession.ExecuteNonQuery(sqlCommand2);
			if ((int)sqlCommand2.Parameters["@ReturnValue"].Value != 1)
			{
				Thread.Sleep(30000);
				continue;
			}
			break;
		}
	}

	internal void ResumeSearchApplication(int reasons)
	{
		if (SearchDatabase == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.PauseResume_SearchDatabaseIsNull));
		}
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetStatusChangeRequest"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@HaveResetRequest", SqlDbType.Int).Value = 0;
			sqlCommand.Parameters.Add("@HavePauseRequest", SqlDbType.Int).Value = 0;
			sqlCommand.Parameters.Add("@Reason", SqlDbType.Int).Value = ~reasons;
			while (true)
			{
				SearchDatabase.SqlSession.ExecuteNonQuery(sqlCommand);
				if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 1)
				{
					Thread.Sleep(30000);
					continue;
				}
				break;
			}
		}
		using SqlCommand sqlCommand2 = new SqlCommand("dbo.proc_MSS_CheckIfStatusChangeComplete");
		sqlCommand2.CommandType = CommandType.StoredProcedure;
		sqlCommand2.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand2.Parameters.Add("@CheckIfResetDone", SqlDbType.Int).Value = 0;
		sqlCommand2.Parameters.Add("@CheckIfPauseDone", SqlDbType.Int).Value = 0;
		sqlCommand2.Parameters.Add("@CheckIfResumeDone", SqlDbType.Int).Value = 1;
		sqlCommand2.Parameters.Add("@Reason", SqlDbType.Int).Value = ~reasons;
		while (true)
		{
			SearchDatabase.SqlSession.ExecuteNonQuery(sqlCommand2);
			if ((int)sqlCommand2.Parameters["@ReturnValue"].Value != 1)
			{
				Thread.Sleep(30000);
				continue;
			}
			break;
		}
	}

	internal void UpdateDiacriticSensitive(bool diacriticsSensitiveParam)
	{
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
		}
		if (SPServer.Local != base.Server)
		{
			ULS.SendTraceTag(1684761911u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Bailing out of UpdateDiacriticSensitive b/c it must be run on server '{0}'.", base.Server.Name);
			throw new InvalidOperationException(string.Format(StringResourceManager.GetString(LocStringId.IncorrectServer), base.Server.Name));
		}
		SearchAdminUtils.SetBoolProperty(this, "diacriticSensitive", diacriticsSensitiveParam);
	}

	internal long ValidateLocation(string location, long minimumFreeDiskSpace)
	{
		if (location == null || location.Trim().Length == 0)
		{
			return -1L;
		}
		location = location.Trim();
		long num = 0L;
		return SearchAdminUtils.ValidateApplicationPath(location, minimumFreeDiskSpace);
	}

	internal void Synchronize(bool installGathererApplication)
	{
		Synchronize(installGathererApplication, startIncrementalCrawl: true, startFullCrawl: false);
	}

	internal void Synchronize(bool installGathererApplication, bool startIncrementalCrawl, bool startFullCrawl)
	{
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
		}
		base.Service.Provision();
		if (SPServer.Local != base.Server)
		{
			throw new InvalidOperationException(string.Format(StringResourceManager.GetString(LocStringId.IncorrectServer), base.Server.Name));
		}
		ULS.SendTraceTag(1684761912u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Configuring the WSS Search NT service global properties & access list...");
		new Gatherer(this, null, "WSS_WPG", "WSS_ADMIN_WPG").Provision();
		SearchAdminUtils.InstallConnectionStrings(SearchService);
		if (SearchDatabase.Status != SPObjectStatus.Online)
		{
			return;
		}
		SearchDatabase.Synchronize();
		SearchAdminUtils.RefreshIndexerPropertyInMSSConfiguration(this);
		string indexLocation = IndexLocation;
		if (string.IsNullOrEmpty(indexLocation))
		{
			UpdateIndexLocation(DefaultIndexLocation);
			indexLocation = IndexLocation;
		}
		if (!installGathererApplication && base.Status == SPObjectStatus.Online && GathererApplication.ApplicationObject == null)
		{
			ULS.SendTraceTag(1684761913u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The WSS Search application doesn't exist although the SPSearchserviceInstance is Online. installGathererApplication = '{0}'", installGathererApplication.ToString());
			installGathererApplication = true;
			if (m_ApplicationGuid == Guid.Empty)
			{
				m_ApplicationGuid = Guid.NewGuid();
				ULS.SendTraceTag(1684762160u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "[Synchronize] The WSS Search application name is the empty guid. Upgrading to a fresh guid: '{0}'", ApplicationName);
				Update();
			}
		}
		bool flag = true;
		if (installGathererApplication)
		{
			flag = GathererApplication.Provision();
		}
		if (flag && !SearchAdminUtils.IsPostSetupConfigurationRunning())
		{
			GathererApplication.PrimaryGathererProject.ProvisionContentSources();
			if (startIncrementalCrawl)
			{
				GathererApplication.PrimaryGathererProject.IncrementalCatalogCrawl();
			}
			else if (startFullCrawl)
			{
				GathererApplication.PrimaryGathererProject.FullCatalogCrawl();
			}
		}
		long num = 0L;
		if (!string.IsNullOrEmpty(indexLocation))
		{
			string path = Path.Combine(indexLocation, ApplicationName);
			DirTreeNode dirTreeNode = new DirTreeNode();
			DirectoryInfo directoryInfo = new DirectoryInfo(path);
			if (directoryInfo.Exists)
			{
				num = dirTreeNode.Populate(directoryInfo, 100L);
			}
		}
		long num2 = (long)((double)num * 1.2 + 31457280.0);
		if ((double)num2 > (double)m_IndexSize * 1.1 || (double)num2 < (double)m_IndexSize / 1.1)
		{
			m_IndexSize = num2;
			Update();
		}
		SPSearchLastBackup sPSearchLastBackupObj = SPSearchLastBackup.GetSPSearchLastBackupObj(this);
		if (!(sPSearchLastBackupObj != null))
		{
			return;
		}
		TimeSpan maxBackupTime = TimeSpan.FromMinutes(SearchService.MaxBackupDuration);
		if (!sPSearchLastBackupObj.IsTimeElapsed(maxBackupTime))
		{
			return;
		}
		ResumeSearchApplication(2);
		try
		{
			sPSearchLastBackupObj.Delete();
		}
		catch (SPDeletedConcurrencyException)
		{
		}
	}

	public override void Update()
	{
		if (proxy == null || (!ProxyTypeChanged && proxyServer == proxy.Address && proxyBypassLocal == proxy.BypassProxyOnLocal && string.CompareOrdinal(string.Join(";", proxyBypassAddresses), string.Join(";", proxy.BypassList)) == 0))
		{
			base.Update();
			return;
		}
		proxyServer = proxy.Address;
		proxyBypassLocal = proxy.BypassProxyOnLocal;
		proxyBypassAddresses = proxy.BypassList;
		base.Update();
		ProxyTypeChanged = false;
		base.Service.Update();
	}

	public override void Provision()
	{
		try
		{
			ProvisionWihtoutException();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(624007u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Exception while Provisioing the SPSearch Ignoring {0}", ex.Message);
		}
	}

	private void ProvisionWihtoutException()
	{
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
		}
		if (SPServer.Local != base.Server)
		{
			throw new InvalidOperationException(string.Format(StringResourceManager.GetString(LocStringId.IncorrectServer), base.Server.Name));
		}
		if (SPServer.LocalServerRole != SPServerRole.SingleServer && SearchService.ProcessIdentity.CurrentIdentityType != IdentityType.SpecificUser)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.SPSearchServiceInstance_NonBuiltinAccount));
		}
		if (base.Status != SPObjectStatus.Provisioning)
		{
			SPObjectStatus status = base.Status;
			ULS.SendTraceTag(1684762161u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SPSearchServiceInstance: Changing Status from '{0}' to 'Provisioning'...", base.Status);
			try
			{
				base.Status = SPObjectStatus.Provisioning;
				Update();
			}
			catch
			{
				base.Status = status;
				throw;
			}
		}
		if (string.IsNullOrEmpty(m_DefaultIndexLocation))
		{
			m_DefaultIndexLocation = SearchAdminUtils.DefaultInstallationIndexLocation;
			Update();
		}
		if (NonAdminStartAddressCount != 0 && base.Status != SPObjectStatus.Online)
		{
			NonAdminStartAddressCount = 0u;
			Update();
		}
		if (m_ApplicationGuid == Guid.Empty)
		{
			m_ApplicationGuid = Guid.NewGuid();
			ULS.SendTraceTag(1684762162u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The WSS Search application name is the empty guid. Upgrading to a fresh guid: '{0}'", ApplicationName);
			Update();
		}
		Stop();
		string username = (base.Service as SPSearchService).ProcessIdentity.Username;
		ULS.SendTraceTag(1684762163u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Provisioning WSS Search with NT service account '{0}'.", username);
		new RegistryRoot("WSS_WPG", "WSS_ADMIN_WPG", "Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search").EnsureACL(username);
		new ServiceRegistry("WSS_WPG", "WSS_ADMIN_WPG", "35500004-0200-0000-0000-000000000000").EnsureACL(username);
		SPServer.GrantVssAccess(username);
		string text = null;
		bool flag = false;
		int num = -1;
		try
		{
			if (IsConfigurationOnline)
			{
				num = SearchDatabase.SqlSession.ConnectionTimeout;
				SearchDatabase.SqlSession.ConnectionTimeout = ((num == 0 || num > 60) ? num : 60);
				text = IndexLocation;
				flag = string.IsNullOrEmpty(text);
				if (flag)
				{
					text = DefaultIndexLocation;
				}
				ULS.SendTraceTag(1684762164u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Allow the service account FC over the index location at '{0}'", text);
				DirectoryInfo directoryInfo = SPServer.CreateApplicationDirectory(text);
				new FileSystem("WSS_WPG", "WSS_ADMIN_WPG").EnsureACL(directoryInfo, username);
			}
			string text2 = SearchService.CrawlAccount;
			if (string.IsNullOrEmpty(text2))
			{
				text2 = username;
			}
			foreach (SPWebApplication item in new SPWebApplicationCollection(SPWebService.ContentService))
			{
				SearchAdminUtils.EnsureFullReadAccess(item, text2);
			}
			base.Provision();
			ProvisionDatabase();
			if (flag)
			{
				UpdateIndexLocation(text);
			}
			if (SPManager.Instance.Mode == Mode.None)
			{
				Synchronize(installGathererApplication: true);
				SPSearchJobDefinition.ProvisionJob();
			}
		}
		finally
		{
			if (num != -1 && SearchDatabase.SqlSession.ConnectionTimeout != num)
			{
				SearchDatabase.SqlSession.ConnectionTimeout = num;
			}
		}
		if (base.Status != SPObjectStatus.Online)
		{
			SPObjectStatus status2 = base.Status;
			try
			{
				base.Status = SPObjectStatus.Online;
				Update();
			}
			catch
			{
				base.Status = status2;
				throw;
			}
		}
	}

	public override void Unprovision()
	{
		if (SPServer.Local == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.NoFarm));
		}
		if (SPServer.Local != base.Server)
		{
			throw new InvalidOperationException(string.Format(StringResourceManager.GetString(LocStringId.IncorrectServer), base.Server.Name));
		}
		if (NonAdminStartAddressCount != 0)
		{
			NonAdminStartAddressCount = 0u;
			Update();
		}
		if (base.Status != SPObjectStatus.Unprovisioning)
		{
			base.Status = SPObjectStatus.Unprovisioning;
			Update();
		}
		foreach (SPContentDatabase item in new SPPersistedDependencyCollection<SPContentDatabase>(this))
		{
			item.SearchServiceInstance = null;
			item.Update();
		}
		GathererApplication.Unprovision();
		SPSearchDatabase searchDatabase = SearchDatabase;
		if (searchDatabase != null)
		{
			SearchDatabase = null;
			Update();
			searchDatabase.Unprovision();
			searchDatabase.Delete();
		}
		UnprovisionJob();
		new ApplicationsRegistry("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search").UnprovisionStaleApplications();
		base.Unprovision();
	}

	public override void Delete()
	{
		foreach (SPServiceInstanceJobDefinition item in new SPPersistedDependencyCollection<SPServiceInstanceJobDefinition>(this))
		{
			item.Delete();
		}
		foreach (SPContentDatabase item2 in new SPPersistedDependencyCollection<SPContentDatabase>(this))
		{
			item2.SearchServiceInstance = null;
			item2.Update();
		}
		base.Delete();
	}

	internal void UpdateExistingSearchServiceInstanceObjects()
	{
		ULS.SendTraceTag(1718905136u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Updating existing objects associated with SPSearchServiceInstance running on server: {0}", new object[1] { base.Server.Name }));
		if (m_ApplicationGuid != Guid.Empty)
		{
			ULS.SendTraceTag(1718905137u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Updating m_ApplicationGuid from {0} to an empty Guid. This is to ensure that the gatherer application is provisioned.", new object[1] { m_ApplicationGuid.ToString() }));
			m_ApplicationGuid = Guid.Empty;
		}
		if (!SearchAdminUtils.IsNullOrEmptyString(m_DefaultIndexLocation))
		{
			ULS.SendTraceTag(1718905138u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Updating m_DefaultIndexLocation from {0} to null. This is to ensure that the updated default index location is picked up.", new object[1] { m_DefaultIndexLocation }));
			m_DefaultIndexLocation = null;
		}
		SPSearchDatabase sPSearchDatabase = null;
		if (m_Database != null)
		{
			ULS.SendTraceTag(1718905139u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Re-associating the SearchDatabase object associated with this Search Service Instance to null. This is to ensure that a new WSS Search database is created.");
			sPSearchDatabase = m_Database;
			m_Database = null;
		}
		Update();
		if (sPSearchDatabase != null)
		{
			try
			{
				sPSearchDatabase.Delete();
			}
			catch (InvalidOperationException ex)
			{
				ULS.SendTraceTag(1731224695u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "{0}", ex);
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(1731224696u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "{0}", ex2);
			}
		}
	}

	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation args)
	{
		return true;
	}

	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation args)
	{
		args.SetParameter("Id", base.Id);
		args.SetParameter("SPSearchName", ApplicationName);
		args.SetParameter("SPLocation", DefaultIndexLocation);
		return true;
	}

	bool IBackupRestore.OnBackup(object sender, SPBackupInformation args)
	{
		args.CurrentProgress = 50;
		ULS.SendTraceTag(1684762165u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Entering OnBackup for Search application '{0}'", ApplicationName);
		string indexPath = Path.Combine(IndexLocation, ApplicationName);
		string backupPath = Path.Combine(args.Location, ApplicationName);
		SPSearchLastBackup.CreateSPSearchLastBackupObj(this);
		SearchBaseBackupRestoreTimerJob.CreateJobAndWaitForCompletion(new SPSearchBackupRestoreTimerJob(base.Server, ApplicationName, indexPath, backupPath, BackupRestoreOperation.Pause));
		SearchBaseBackupRestoreTimerJob.CreateJobAndWaitForCompletion(new SPSearchBackupRestoreTimerJob(base.Server, ApplicationName, indexPath, backupPath, BackupRestoreOperation.Backup));
		return true;
	}

	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation args)
	{
		string indexLocation = IndexLocation;
		string backupPath = Path.Combine(args.Location, ApplicationName);
		SearchBaseBackupRestoreTimerJob.CreateJobAndWaitForCompletion(new SPSearchBackupRestoreTimerJob(base.Server, ApplicationName, indexLocation, backupPath, BackupRestoreOperation.Resume));
		SPSearchLastBackup sPSearchLastBackupObj = SPSearchLastBackup.GetSPSearchLastBackupObj(this);
		if (sPSearchLastBackupObj != null)
		{
			try
			{
				sPSearchLastBackupObj.Delete();
			}
			catch (SPDeletedConcurrencyException)
			{
			}
		}
		args.CurrentProgress = 100;
		return true;
	}

	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.SPSearchServiceInstance_BR_TypeFmt_Text), new object[1] { base.Server.Name }));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", StringResourceManager.GetString(LocStringId.SPSearchServiceInstance_BR_Description_Text));
		if (SearchDatabase != null)
		{
			SearchDatabase.CanSelectForBackup = false;
			SearchDatabase.CanSelectForRestore = false;
			SearchDatabase.AddBackupObjects(sPBackupRestoreObject);
		}
	}

	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation args)
	{
		string parameter = args.GetParameter("SPSearchName");
		ULS.SendTraceTag(1684762166u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.Verbose, "WSS Search OnPreRestore: Search Application '{0}'.", parameter);
		return true;
	}

	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation args)
	{
		args.CurrentProgress = 50;
		string parameter = args.GetParameter("SPSearchName");
		SPSearchService service = SPSearchService.GetService(null);
		SPSearchServiceInstance application = service.GetApplication(parameter, throwIfError: false);
		if (application == null)
		{
			ULS.SendTraceTag(1684762167u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.High, "Could not find a WSS Search service with application name '{0}'; skip SPSearch index restore.", parameter);
			return true;
		}
		SPSearchLastBackup sPSearchLastBackupObj = SPSearchLastBackup.GetSPSearchLastBackupObj(application);
		if (sPSearchLastBackupObj != null)
		{
			try
			{
				sPSearchLastBackupObj.Delete();
			}
			catch (SPDeletedConcurrencyException)
			{
			}
		}
		string empty = string.Empty;
		empty = ((args.RestoreMethod != SPRestoreMethodType.New) ? args.GetParameter("SPLocation") : args.GetParameter("SPNewLocation"));
		string indexPath = Path.Combine(empty, parameter);
		string backupPath = Path.Combine(args.Location, parameter);
		SearchBaseBackupRestoreTimerJob.CreateJobAndWaitForCompletion(new SPSearchBackupRestoreTimerJob(application.Server, parameter, indexPath, backupPath, BackupRestoreOperation.Unprovision));
		SearchBaseBackupRestoreTimerJob.CreateJobAndWaitForCompletion(new SPSearchBackupRestoreTimerJob(application.Server, parameter, indexPath, backupPath, BackupRestoreOperation.Restore));
		return true;
	}

	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation args)
	{
		string parameter = args.GetParameter("SPSearchName");
		SPSearchService service = SPSearchService.GetService(null);
		SPSearchServiceInstance application = service.GetApplication(parameter, throwIfError: false);
		if (application == null)
		{
			ULS.SendTraceTag(1684762168u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.High, "Could not find a WSS Search service with application name '{0}'; skip SPSearch index restore.", parameter);
			return true;
		}
		if (args.Children[0] != null)
		{
			SPSearchDatabase sPSearchDatabase = args.Children[0].IBackupRestore as SPSearchDatabase;
			if (sPSearchDatabase != null)
			{
				application.SearchDatabase = sPSearchDatabase;
			}
			else
			{
				ULS.SendTraceTag(1684762169u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.Unexpected, "SPSearchServiceInstance.OnPostRestore: corrupted backup tree (searchDB == null)");
			}
		}
		else
		{
			ULS.SendTraceTag(1684762416u, ULSCat.msoulscat_SEARCH_Backup, ULSTraceLevel.Unexpected, "SPSearchServiceInstance.OnPostRestore: corrupted backup tree (args.Children[0] == null)");
		}
		string empty = string.Empty;
		empty = ((args.RestoreMethod != SPRestoreMethodType.New) ? args.GetParameter("SPLocation") : args.GetParameter("SPNewLocation"));
		SearchAdminUtils.SetStringProperty(application, "indexLocation", empty);
		application.Update();
		SearchBaseBackupRestoreTimerJob.CreateJobAndWaitForCompletion(new SPSearchBackupRestoreTimerJob(application.Server, parameter, null, null, BackupRestoreOperation.Provision));
		args.CurrentProgress = 100;
		return true;
	}

	private string GetServiceInstanceUrl()
	{
		return "SPSearchServiceInstanceSettings.aspx?ServerId=" + base.Server.Id.ToString();
	}

	private void UnprovisionJob()
	{
		foreach (SPServiceInstance instance in base.Service.Instances)
		{
			SPWindowsServiceInstance sPWindowsServiceInstance = instance as SPWindowsServiceInstance;
			if (sPWindowsServiceInstance == null)
			{
				continue;
			}
			if (sPWindowsServiceInstance == this)
			{
				if (base.Status != SPObjectStatus.Unprovisioning && base.Status != SPObjectStatus.Disabled)
				{
					return;
				}
			}
			else if (sPWindowsServiceInstance.Status != SPObjectStatus.Disabled)
			{
				return;
			}
		}
		SPSearchJobDefinition searchJobDefinition = SPSearchJobDefinition.GetSearchJobDefinition(SearchService);
		if (null != searchJobDefinition)
		{
			searchJobDefinition.Unprovision();
			searchJobDefinition.Delete();
		}
	}

	private void ProvisionDatabase()
	{
		if (SearchDatabase == null)
		{
			SearchDatabase = SPSearchDatabase.Create(base.Server.Name);
		}
		bool flag = false;
		ULS.SendTraceTag(1684762417u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Provision database instance status {0} database status {1}", base.Status.ToString(), SearchDatabase.Status.ToString());
		if (SearchDatabase.Status != SPObjectStatus.Online && SearchDatabase.Status != SPObjectStatus.Upgrading)
		{
			try
			{
				SearchDatabase.Provision();
				Update();
			}
			catch (SPUncleanDatabaseException)
			{
				if (!SearchDatabase.CreatedAutomatically)
				{
					throw;
				}
				flag = true;
			}
			catch (SqlException ex2)
			{
				foreach (SqlError error in ex2.Errors)
				{
					if (error.Number == 5170)
					{
						flag = true;
						break;
					}
				}
				if (!flag)
				{
					throw;
				}
			}
		}
		if (flag)
		{
			SPSearchDatabase searchDatabase = SearchDatabase;
			SearchDatabase = null;
			if (searchDatabase.WasCreated)
			{
				Update();
				searchDatabase.Delete();
			}
			SearchDatabase = SPSearchDatabase.Create(base.Server.Name + "_" + Guid.NewGuid().ToString("N"));
			SearchDatabase.Provision();
			Update();
		}
		SearchDatabase.Synchronize();
	}
}
