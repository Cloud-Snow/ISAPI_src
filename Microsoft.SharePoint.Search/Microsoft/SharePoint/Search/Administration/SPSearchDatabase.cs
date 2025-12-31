using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Security.Principal;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Search.Administration;

[Guid("1116864E-0245-4670-A6D8-A7109FBBB244")]
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public sealed class SPSearchDatabase : SPDatabase
{
	[Persisted]
	private bool createdAutomatically;

	[Persisted]
	private DateTime nextDatabaseCleanup;

	internal bool CreatedAutomatically => createdAutomatically;

	public SPSearchDatabase()
	{
	}

	private SPSearchDatabase(string databaseName, SPDatabaseServiceInstance databaseServiceInstance)
		: base(databaseName, databaseServiceInstance)
	{
		ULS.SendTraceTag(1684761395u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Creating database OM object with integrated security for database '{0}'.", base.Name);
		if (databaseName == null || databaseName.Trim().Length == 0)
		{
			throw new ArgumentNullException("databaseName");
		}
		if (databaseServiceInstance == null)
		{
			throw new ArgumentNullException("databaseServiceInstance");
		}
		Initialize();
	}

	private SPSearchDatabase(string databaseName, SPDatabaseServiceInstance databaseServiceInstance, string databaseUsername, string databasePassword)
		: base(databaseName, databaseServiceInstance)
	{
		if (string.IsNullOrEmpty(databaseUsername))
		{
			ULS.SendTraceTag(1684761396u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Creating database OM object with integrated security for database '{0}'.", base.Name);
		}
		else
		{
			ULS.SendTraceTag(1684761397u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Creating database OM object with SQL auth for database '{0}'.", base.Name);
		}
		base.Username = databaseUsername;
		base.Password = databasePassword;
		Initialize();
	}

	public override void Provision()
	{
		Dictionary<string, bool> dictionary = new Dictionary<string, bool>(2);
		dictionary.Add(SPDatabase.SqlDatabaseOption[7], value: true);
		dictionary.Add(SPDatabase.SqlDatabaseOption[23], value: true);
		try
		{
			ULS.SendTraceTag(1684761398u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Ensure the database exists");
			SPDatabaseManager sPDatabaseManager = new SPDatabaseManager(base.SqlSession);
			using (TextReader provisioningScriptStream = sPDatabaseManager.GetDDLStreamReader())
			{
				SPDatabase.Provision(new SqlConnectionStringBuilder(base.DatabaseConnectionString), provisioningScriptStream, dictionary);
			}
			Update();
			sPDatabaseManager.Install();
			ULS.SendTraceTag(1684761399u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search SQL bootstrapping succeeded. If you don't see this trace, then SQL probably crashed.");
		}
		catch (SqlException exception)
		{
			throw SearchAdminUtils.TranslateException(exception);
		}
		base.Status = SPObjectStatus.Online;
		Update();
		Synchronize();
	}

	public override void AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (parent == null)
		{
			throw new ArgumentNullException("parent");
		}
		SPSearchServiceInstance sPSearchServiceInstance = parent.IBackupRestore as SPSearchServiceInstance;
		if (sPSearchServiceInstance == null)
		{
			throw new ArgumentException("parent.Parent type is unexpected", "parent");
		}
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.SPSearchDatabase_BR_TypeFmt_Text), new object[1] { sPSearchServiceInstance.Server.Name }));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", StringResourceManager.GetString(LocStringId.SPSearchDatabase_BR_Description_Text));
	}

	public override bool OnRestore(object sender, SPRestoreInformation args)
	{
		nextDatabaseCleanup = SearchAdminUtils.GetNextDatabaseCleanupTime(7);
		return base.OnRestore(sender, args);
	}

	internal void Synchronize()
	{
		ProvisionAccess();
		ProvisionwebApplicationAccess();
		CleanupIf();
	}

	public static SPSearchDatabase Create(SqlConnectionStringBuilder connectionString)
	{
		if (connectionString == null)
		{
			throw new ArgumentNullException("connectionString", StringResourceManager.GetString(LocStringId.DataSourceMissingOrInvalidError));
		}
		return Create(connectionString.DataSource, connectionString.InitialCatalog, connectionString.IntegratedSecurity ? null : connectionString.UserID, connectionString.IntegratedSecurity ? null : connectionString.Password);
	}

	internal static SPSearchDatabase Create(string databaseServer, string databaseName, string databaseUsername, string databasePassword)
	{
		ULS.SendTraceTag(1684761400u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Creating database OM object with the following settings: Server = '{0}', Name = '{1}', Username = '{2}', Integrated security = '{3}'.", databaseServer, databaseName, databaseUsername, string.IsNullOrEmpty(databaseUsername) ? "On" : "Off");
		if (databaseServer == null || databaseServer.Trim().Length == 0)
		{
			throw new ArgumentNullException("databaseServer", StringResourceManager.GetString(LocStringId.DataSourceMissingOrInvalidError));
		}
		if (databaseName == null || databaseName.Trim().Length == 0)
		{
			throw new ArgumentNullException("databaseName", StringResourceManager.GetString(LocStringId.InitialCatalogMissingOrInvalidError));
		}
		string server = null;
		string instance = null;
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905437u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			server = SPServer.Local.Name;
			instance = "Sharepoint";
		}
		if (string.IsNullOrEmpty(server))
		{
			SPSqlConnectionString.SplitServerAndInstance(databaseServer, out server, out instance);
		}
		SPFarm local = SPFarm.Local;
		SPServer sPServer = new SPServer(server);
		local.Servers.Ensure(sPServer);
		SPDatabaseService value = local.Services.GetValue<SPDatabaseService>();
		if (value == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.MissingDatabaseService));
		}
		SPDatabaseServiceInstance sPDatabaseServiceInstance = new SPDatabaseServiceInstance(instance, sPServer, value);
		sPServer.ServiceInstances.Ensure(sPDatabaseServiceInstance);
		SPDatabase value2 = sPDatabaseServiceInstance.Databases.GetValue<SPDatabase>(databaseName);
		if (value2 != null)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.DatabaseAlreadyRegisteredError), "databaseName");
		}
		if (string.IsNullOrEmpty(databaseUsername))
		{
			return new SPSearchDatabase(databaseName, sPDatabaseServiceInstance);
		}
		return new SPSearchDatabase(databaseName, sPDatabaseServiceInstance, databaseUsername, databasePassword);
	}

	internal static SPSearchDatabase Create(string databaseNameSuffix)
	{
		SPDatabaseServiceInstance defaultDatabaseInstance = SPWebService.ContentService.DefaultDatabaseInstance;
		if (defaultDatabaseInstance == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.MissingDefaultContentDatabaseInstance));
		}
		string databaseName = "WSS_Search_" + databaseNameSuffix;
		SPSearchDatabase sPSearchDatabase = Create(defaultDatabaseInstance.NormalizedDataSource, databaseName);
		sPSearchDatabase.createdAutomatically = true;
		return sPSearchDatabase;
	}

	internal void ProvisionAccess()
	{
		SearchDatabaseRoleManager.AddSearchRolesToDatabase(base.SqlSession);
		SPSearchService sPSearchService = SPSearchServiceInstance.Local.Service.Clone() as SPSearchService;
		SPProcessIdentity processIdentity = sPSearchService.ProcessIdentity;
		string username = processIdentity.Username;
		string crawlAccount = sPSearchService.CrawlAccount;
		SPServer sPServer = null;
		using (IEnumerator<SPSearchServiceInstance> enumerator = new SPPersistedDependencyCollection<SPSearchServiceInstance>(this).GetEnumerator())
		{
			if (enumerator.MoveNext())
			{
				SPSearchServiceInstance current = enumerator.Current;
				sPServer = current.Server;
			}
		}
		bool flag = base.Server != sPServer;
		if (!flag || processIdentity.CurrentIdentityType == IdentityType.SpecificUser)
		{
			EnsureAccess(username, SearchDatabaseRoleManager.RoleNames.SPSearchDBAdmin);
		}
		else
		{
			ULS.SendTraceTag(1684761401u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "No granting remote SQL access to the local built-in Service account '{0}'.", username);
		}
		if (!string.IsNullOrEmpty(crawlAccount))
		{
			if (!flag || SearchAdminUtils.GetIdentityType(crawlAccount) == IdentityType.SpecificUser)
			{
				EnsureAccess(crawlAccount, SearchDatabaseRoleManager.RoleNames.SPSearchDBAdmin);
				return;
			}
			ULS.SendTraceTag(1684761648u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "No granting remote SQL access to a local built-in Crawl account '{0}'.", crawlAccount);
		}
	}

	internal void ProvisionwebApplicationAccess()
	{
		ProvisionWssServiceAccess(SPWebService.ContentService);
		ProvisionWssServiceAccess(SPWebService.AdministrationService);
	}

	internal void CleanupIf()
	{
		if (nextDatabaseCleanup - DateTime.Now < TimeSpan.FromMinutes(30.0))
		{
			ULS.SendTraceTag(1684761649u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search: Cleaning the Search database '{0}'...", base.Name);
			using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_Cleanup"))
			{
				sqlCommand.CommandTimeout = 0;
				sqlCommand.CommandType = CommandType.StoredProcedure;
				base.SqlSession.ExecuteNonQuery(sqlCommand);
			}
			ULS.SendTraceTag(1684761650u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search: Finished cleaning the Search database '{0}'.", base.Name);
			nextDatabaseCleanup = SearchAdminUtils.GetNextDatabaseCleanupTime(7);
			Update();
		}
	}

	private void Initialize()
	{
		CanSelectForBackup = false;
		CanSelectForRestore = false;
		base.Status = SPObjectStatus.Disabled;
		nextDatabaseCleanup = SearchAdminUtils.GetNextDatabaseCleanupTime(14);
	}

	private static SPSearchDatabase Create(string databaseServer, string databaseName)
	{
		return Create(databaseServer, databaseName, null, null);
	}

	private void ProvisionWssServiceAccess(SPWebService wssService)
	{
		if (wssService == null)
		{
			return;
		}
		foreach (SPWebApplication webApplication in wssService.WebApplications)
		{
			SPApplicationPool applicationPool = webApplication.ApplicationPool;
			if (null != applicationPool)
			{
				try
				{
					bool isMachineAccount;
					string relativeApplicationPoolIdentity = applicationPool.GetRelativeApplicationPoolIdentity(base.Server, out isMachineAccount);
					EnsureAccess(relativeApplicationPoolIdentity, "db_owner");
				}
				catch (IdentityNotMappedException)
				{
				}
			}
		}
	}
}
