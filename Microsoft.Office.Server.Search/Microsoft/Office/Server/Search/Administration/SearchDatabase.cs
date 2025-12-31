using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Security.Principal;
using System.Threading;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.SharepointIsolation;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.AccessControl;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class SearchDatabase : SPScaleOutDatabase, Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup
{
	private SqlSession sqlSession;

	private SqlDatabaseManager sqlDatabaseManager;

	private Guid oldGuid = Guid.Empty;

	private Thread backupThread;

	private Exception backupException;

	private bool? isSqlExpress = null;

	public string FullName
	{
		get
		{
			string name = base.Name;
			SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(base.DatabaseConnectionString);
			return sqlConnectionStringBuilder.DataSource + ":" + name;
		}
	}

	protected abstract string FriendlyName { get; }

	protected abstract string Description { get; }

	internal abstract Microsoft.Office.Server.Search.Administration.DatabaseManager DatabaseManager { get; }

	internal SqlSession SqlSession
	{
		get
		{
			if (sqlSession == null)
			{
				sqlSession = SqlSession.GetSession(SearchDatabaseConnectionString);
			}
			return sqlSession;
		}
	}

	internal string SearchDatabaseConnectionString => base.DatabaseConnectionString;

	private SqlDatabaseManager SqlDatabaseManager
	{
		get
		{
			if (sqlDatabaseManager == null)
			{
				sqlDatabaseManager = SqlDatabaseManager.FromConnectionString(base.DatabaseConnectionString);
			}
			return sqlDatabaseManager;
		}
	}

	internal Guid OldGuid => oldGuid;

	protected abstract Guid VersionGuid { get; }

	protected abstract string InvalidDatabaseLocalizedExceptionMessage { get; }

	public override bool IncludeInVssBackup => false;

	private bool DatabaseExists => base.Exists;

	public SearchDatabase()
	{
	}

	public SearchDatabase(string name, SPDatabaseServiceInstance databaseService)
		: base(name, databaseService)
	{
	}

	public override void Provision()
	{
		Provision(sqlRestore: false);
	}

	public void Provision(bool sqlRestore)
	{
		if (!sqlRestore || !DatabaseExists)
		{
			BaseProvision();
		}
		SqlConnection.ClearAllPools();
		Microsoft.Office.Server.Search.Administration.DatabaseManager databaseManager = DatabaseManager;
		databaseManager.NeedsRestore = sqlRestore;
		databaseManager.Install();
		base.Status = SPObjectStatus.Online;
		BaseUpdate();
	}

	protected virtual void WriteInitialValues()
	{
	}

	private void BaseProvision()
	{
		Dictionary<DatabaseOptions, bool> dictionary = new Dictionary<DatabaseOptions, bool>(1);
		dictionary.Add(DatabaseOptions.AutoClose, value: false);
		dictionary.Add(DatabaseOptions.ArithAbort, value: true);
		dictionary.Add(DatabaseOptions.TruncLogOnChkpt, value: true);
		string databaseConnectionString = base.DatabaseConnectionString;
		SPDatabase.Provision(new SqlConnectionStringBuilder(databaseConnectionString), new StringReader(""), dictionary);
	}

	private void BaseUpdate()
	{
		Update();
		base.ServiceInstance.Update();
	}

	internal void InitAndValidate(Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters databaseParameters, SPDatabaseValidation validationParameters)
	{
		if (validationParameters == SPDatabaseValidation.AttachExisting)
		{
			ValidateDatabase();
		}
		CanSelectForBackup = false;
		CanSelectForRestore = false;
		if (databaseParameters != null)
		{
			base.Username = databaseParameters.Username;
			base.Password = databaseParameters.Password;
		}
		AddFailoverServiceInstance(databaseParameters.FailoverPartner);
	}

	internal void ValidateDatabase()
	{
		Version versionForId = GetVersionForId(VersionGuid, null);
		if (versionForId == null || versionForId.Major <= int.Parse("12"))
		{
			Type type = GetType();
			ULS.SendTraceTag(6616080u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "{0}.{1} is not a valid {2}", base.Server.Name, base.Name, type.Name);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, InvalidDatabaseLocalizedExceptionMessage, new object[2]
			{
				base.Server.Name,
				base.Name
			}));
		}
	}

	internal void UpdateAccessRules(SearchServiceApplication searchApp)
	{
		EnsureServiceAccountExist(base.Farm.TimerService.ProcessIdentity);
		Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager.UpdateSearchRolesForDatabase(SqlSession);
		AddUsersToSearchAdminRole(searchApp);
	}

	internal void SynchronizeAccessRules(SearchServiceApplication searchApp)
	{
		EnsureServiceAccountExist(base.Farm.TimerService.ProcessIdentity);
		Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager.AddSearchRolesToDatabase(SqlSession);
		AddUsersToSearchAdminRole(searchApp);
	}

	private void EnsureServiceAccountExist(SPProcessIdentity account)
	{
		if (SqlDatabaseManager.IntegratedSecurity)
		{
			string username = account.Username;
			SqlDatabaseManager.ServerManager.GrantLogin(username);
			SqlDatabaseManager.GrantAccess(username);
			SqlDatabaseManager.ServerManager.AddRoleMember(SqlServerRole.DatabaseCreator, username);
			SqlDatabaseManager.ServerManager.AddRoleMember(SqlServerRole.SecurityAdministrator, username);
		}
		base.ServiceInstance.Update();
	}

	private void AddUsersToSearchAdminRole(SearchServiceApplication searchApp)
	{
		SPCentralAdministrationSecurity administrationAccessControl = searchApp.GetAdministrationAccessControl();
		foreach (SPAclAccessRule<SPCentralAdministrationRights> accessRule in administrationAccessControl.GetAccessRules())
		{
			if (SPClaimProviderManager.IsEncodedClaim(accessRule.Name))
			{
				SPClaim sPClaim = SPClaimProviderManager.Local.DecodeClaim(accessRule.Name);
				GrantDatabaseRole(sPClaim.Value, Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager.RoleNames.SPSearchDBAdmin);
			}
			else
			{
				GrantDatabaseRole(accessRule.Name, Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager.RoleNames.SPSearchDBAdmin);
			}
		}
		string username = searchApp.SearchService.ProcessIdentity.Username;
		GrantDatabaseRole(username, Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager.RoleNames.SPSearchDBAdmin);
		NTAccount nTAccount = (NTAccount)searchApp.ApplicationPool.GetSecurityIdentifier().Translate(typeof(NTAccount));
		GrantDatabaseRole(nTAccount.ToString(), Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager.RoleNames.SPSearchDBAdmin);
		string username2 = base.Farm.TimerService.ProcessIdentity.Username;
		GrantDatabaseRole(username2, Microsoft.Office.Server.Search.Administration.SearchDatabaseRoleManager.RoleNames.SPSearchDBAdmin);
	}

	internal void GrantDatabaseRole(string username, string role)
	{
		if (SqlDatabaseManager.IntegratedSecurity)
		{
			SqlDatabaseManager.ServerManager.GrantLogin(username);
			SqlDatabaseManager.GrantAccess(username);
			SqlDatabaseManager.AddRoleMember(role, username);
		}
		else
		{
			ULS.SendTraceTag(591369u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchDatabase::GrantDatabaseRole - SQL auth mode, skip granting access to NT user.");
		}
	}

	public override void AddBackupObjects(SPBackupRestoreObject parent)
	{
		if (parent == null)
		{
			throw new ArgumentNullException("parent");
		}
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", FriendlyName);
		sPBackupRestoreObject.Information.SetParameter("SPDescription", Description);
	}

	public override bool OnBackup(object sender, SPBackupInformation args)
	{
		if (SearchServiceApplication.HasFailures(args.Parent.Information))
		{
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
			return false;
		}
		if (args.Parent.CurrentPhase == SPBackupRestorePhaseType.NotSelected)
		{
			return base.OnBackup(sender, args);
		}
		return true;
	}

	public override bool OnBackupComplete(object sender, SPBackupInformation args)
	{
		if (SearchServiceApplication.HasFailures(args.Parent.Information))
		{
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
			return false;
		}
		if (args.Parent.CurrentPhase == SPBackupRestorePhaseType.NotSelected)
		{
			return base.OnBackupComplete(sender, args);
		}
		return true;
	}

	public override bool OnRestore(object sender, SPRestoreInformation args)
	{
		if (SearchServiceApplication.HasFailures(args.Parent.Information))
		{
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
			return false;
		}
		oldGuid = base.Id;
		base.OnRestore(sender, args);
		return true;
	}

	void Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup.StartFirstPhaseBackup(SPBackupInformation args)
	{
		backupException = null;
		if (args.BackupMethod == SPBackupMethodType.Full)
		{
			backupThread = new Thread(DoFullBackup);
			backupThread.Start(args);
		}
		Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.StartFirstPhaseBackupChildren(args);
	}

	void Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup.WaitFirstPhaseBackupComplete(SPBackupInformation args)
	{
		Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.WaitFirstPhaseBackupCompleteChildren(args);
		if (args.BackupMethod == SPBackupMethodType.Full)
		{
			backupThread.Join();
			if (backupException != null)
			{
				throw backupException.PreserveStackTrace();
			}
			args.IsDifferentialBackupRequested = true;
		}
	}

	void Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup.StartSecondPhaseBackup(SPBackupInformation args)
	{
		backupThread = new Thread(DoDiffBackup);
		backupThread.Start(args);
		Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.StartSecondPhaseBackupChildren(args);
	}

	void Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup.WaitSecondPhaseBackupComplete(SPBackupInformation args)
	{
		Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.WaitSecondPhaseBackupCompleteChildren(args);
		backupThread.Join();
		if (backupException != null)
		{
			throw backupException.PreserveStackTrace();
		}
	}

	void Microsoft.Office.Server.Search.Administration.ITwoPhaseBackup.AbortBackup(SPBackupInformation args)
	{
		Microsoft.Office.Server.Search.Administration.TwoPhaseBackupHelper.AbortBackupChildren(args);
		if (args.BackupMethod == SPBackupMethodType.Full && backupException != null)
		{
			OnAbort(null, args);
			if (!args.IsFailure)
			{
				args.FailureMessage = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_OperationAborted);
			}
		}
	}

	internal void DoFullBackup(object obj)
	{
		try
		{
			SPBackupInformation info = obj as SPBackupInformation;
			base.OnBackup(null, info);
		}
		catch (Exception ex)
		{
			backupException = ex;
		}
	}

	internal void DoDiffBackup(object obj)
	{
		try
		{
			SPBackupInformation info = obj as SPBackupInformation;
			base.OnBackup(null, info);
			base.OnBackupComplete(null, info);
		}
		catch (Exception ex)
		{
			backupException = ex;
		}
	}

	internal bool IsSqlExpress()
	{
		if (!isSqlExpress.HasValue)
		{
			using SqlCommand sqlCommand = new SqlCommand("select SERVERPROPERTY('edition')");
			sqlCommand.CommandType = CommandType.Text;
			using SqlDataReader sqlDataReader = SqlSession.ExecuteReader(sqlCommand);
			sqlDataReader.Read();
			string text = sqlDataReader.GetString(0);
			int num = text.IndexOf("Express Edition", StringComparison.OrdinalIgnoreCase);
			isSqlExpress = num != -1;
		}
		return isSqlExpress.Value;
	}

	internal float RetrieveDBDataSizeInMB()
	{
		using SqlCommand sqlCommand = new SqlCommand("select sum(convert(bigint,case when status & 64 = 0 then size else 0 end)) from dbo.sysfiles; select sum(a.total_pages) from sys.partitions p join sys.allocation_units a on p.partition_id = a.container_id left join sys.internal_tables it on p.object_id = it.object_id");
		sqlCommand.CommandType = CommandType.Text;
		using SqlDataReader sqlDataReader = SqlSession.ExecuteReader(sqlCommand);
		sqlDataReader.Read();
		long num = (long)sqlDataReader.GetValue(0);
		sqlDataReader.NextResult();
		sqlDataReader.Read();
		long num2 = (long)sqlDataReader.GetValue(0);
		return (float)((num > num2) ? num2 : num) * (1f / 128f);
	}

	internal override int GetMoveChunkWeight(long partitionWeightToMove)
	{
		return 10;
	}

	internal static T CreateInstance<T>(Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters databaseParameters, SPDatabaseValidation validationParameters) where T : SearchDatabase
	{
		if (databaseParameters == null)
		{
			throw new ArgumentNullException("databaseParameters");
		}
		string text = string.Format(CultureInfo.InvariantCulture, "{0}.{1}", new object[2] { databaseParameters.Server, databaseParameters.Database });
		Type typeFromHandle = typeof(T);
		ULS.SendTraceTag(6616081u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Registering new '{0}' database with name '{1}' in configuration database.", typeFromHandle.Name, text);
		databaseParameters.Validate(validationParameters);
		SPDatabaseServiceInstance sPDatabaseServiceInstance = databaseParameters.EnsureServiceInstance();
		T result = (T)Activator.CreateInstance(typeof(T), databaseParameters.Database, sPDatabaseServiceInstance);
		result.InitAndValidate(databaseParameters, validationParameters);
		ULS.SendTraceTag(6616082u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "New database entry '{0}' assigned id '{1}'.", text, result.Id.ToString());
		return result;
	}

	internal static T CreateCleanDatabase<T>(string searchApplicationName, Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters databaseParameters) where T : SearchDatabase
	{
		ULS.SendTraceTag(6616083u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Creating {0} for search application '{1}'", typeof(T).Name, searchApplicationName);
		T result = CreateInstance<T>(databaseParameters, SPDatabaseValidation.None);
		result.EnsureCleanDatabase();
		result.Provision();
		result.WriteInitialValues();
		ULS.SendTraceTag(6616084u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Successfully created '{0}' for search application '{1}'", typeof(T).Name, searchApplicationName);
		return result;
	}

	private void EnsureCleanDatabase()
	{
		if (DatabaseExists)
		{
			ULS.SendTraceTag(6616085u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Database '{0}' already exists. Trying to clean it before provisioning.", base.Name);
			Unprovision();
			if (DatabaseExists)
			{
				throw new InvalidOperationException($"Unprovisioning of database '{base.Name}' failed.");
			}
		}
	}

	internal void CleanupDatabase()
	{
		Unprovision();
		try
		{
			Delete();
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(6616086u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Ignoring exception: {0}", ex);
		}
	}
}
