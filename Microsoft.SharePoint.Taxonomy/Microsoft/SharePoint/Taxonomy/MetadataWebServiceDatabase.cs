using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Taxonomy.Upgrade;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Taxonomy;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Guid("386E0E6A-88D8-42c5-BC80-BD095797CD01")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class MetadataWebServiceDatabase : SPDatabase
{
	internal const string Suffix = "_Metadata";

	private DatabaseStatus preProvisionStatus;

	internal int cacheCheckInterval = PartitionSettings.DefaultCacheCheckInterval;

	internal int maxChannelCache = PartitionSettings.DefaultCacheChannelSize;

	internal DatabaseStatus PreProvisionStatus => preProvisionStatus;

	internal Version DatabaseSprocsVersion => GetVersionForId(typeof(TaxonomyDatabaseSprocsSequence).GUID, new Version(1, 0, 0, 0));

	internal static string SqlScriptFolder => SPUtility.GetCurrentGenericSetupPath("Template\\SQL\\OSRV");

	internal static string SqlScriptFilePath => Path.Combine(SqlScriptFolder, "Taxonomy.sql");

	public MetadataWebServiceDatabase()
	{
	}

	internal MetadataWebServiceDatabase(string name, SPDatabaseServiceInstance serviceInstance)
		: base(name, serviceInstance)
	{
	}

	public override void Provision()
	{
		base.Status = SPObjectStatus.Provisioning;
		Dictionary<DatabaseOptions, bool> dictionary = new Dictionary<DatabaseOptions, bool>(1);
		dictionary.Add(DatabaseOptions.AutoClose, value: false);
		preProvisionStatus = GetDatabaseStatus();
		if (preProvisionStatus == DatabaseStatus.NotExisting || preProvisionStatus == DatabaseStatus.Empty)
		{
			ULS.SendTraceTag(947531882u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Provisioning the MetadataServiceDatabase");
			SPDatabase.Provision(base.DatabaseConnectionString, SqlScriptFilePath, dictionary);
			NeedsUpgrade = false;
			TaxonomyDatabaseAdapter adapterForServiceDatabase = TaxonomyDatabaseMapperBase.GetAdapterForServiceDatabase(this);
			using SqlCommand sqlCommand = new SqlCommand();
			TaxonomySqlSession taxonomySqlSession = adapterForServiceDatabase.CreateSqlSession(TaxonomyDatabaseConnectionType.ReadCommitted);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.CommandText = "proc_ECM_SetServiceSettings";
			sqlCommand.Parameters.Add("@PartitionId", SqlDbType.UniqueIdentifier);
			sqlCommand.Parameters["@PartitionId"].Value = Guid.Empty;
			sqlCommand.Parameters.AddWithValue("@Settings", HttpUtility.HtmlEncode(PartitionSettings.GenerateServiceSettingsXml(Guid.NewGuid(), "", isSyndicationErrorReportEnabled: false, cacheCheckInterval, maxChannelCache, isSearchNotified: false)));
			taxonomySqlSession.ExecuteNonQuery(sqlCommand);
		}
		else
		{
			if (preProvisionStatus != DatabaseStatus.ContainingValidSchema)
			{
				ULS.SendTraceTag(1664443759u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "MetadataWebServiceDatabase does not contain valid scheme");
				throw new InvalidOperationException("MetadataWebServiceDatabase does not contain valid scheme");
			}
			ULS.SendTraceTag(1664443756u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "MetadataWebServiceDatabase contains valid schema");
			if (NeedsUpgrade && !base.ShouldDeferUpgradeActions && !base.ShouldSkipUpgradeForHigherSchemaVersion)
			{
				try
				{
					NeedsUpgrade = true;
					if (!SPManager.PeekIsUpgradeRunning())
					{
						SPManager.Instance.RunUpgradeSession(this, bRecursive: false);
					}
					else
					{
						Upgrade();
					}
					ULS.SendTraceTag(1664443757u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "Finish upgrading MetadataWebServiceDatabase to current schema");
				}
				catch (SPUpgradeException)
				{
					ULS.SendTraceTag(1664443758u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "MetadataWebServiceDatabase {0} upgrade failed during database attach", base.Name);
				}
			}
		}
		GrantOwnerAccessToDatabaseAccount();
		base.Status = SPObjectStatus.Online;
		Update();
	}

	internal static MetadataWebServiceDatabase Create(SPDatabaseParameters databaseParameters)
	{
		if (!IsDatabaseValid(databaseParameters.Database, databaseParameters.Server, out var errorMessage))
		{
			throw new SPException(errorMessage);
		}
		MetadataWebServiceDatabase metadataWebServiceDatabase = CreateOrAttachDatabase(databaseParameters);
		metadataWebServiceDatabase.preProvisionStatus = metadataWebServiceDatabase.GetDatabaseStatus();
		_ = metadataWebServiceDatabase.preProvisionStatus;
		return metadataWebServiceDatabase;
	}

	internal static SPDatabaseParameters CreateDatabaseParameters(string databaseName, string databaseServer, string sharedAppName)
	{
		return CreateDatabaseParameters(databaseName, databaseServer, sharedAppName, null, null);
	}

	internal static SPDatabaseParameters CreateDatabaseParameters(string databaseName, string databaseServer, string sharedAppName, string sqlAuthUserName, string sqlAuthPassword)
	{
		SPDatabaseParameters sPDatabaseParameters = null;
		string initialCatalog = (string.IsNullOrEmpty(databaseName) ? (sharedAppName + "_Metadata") : databaseName);
		string dataSource = (string.IsNullOrEmpty(databaseServer) ? null : databaseServer);
		SPDatabaseParameterOptions options = (string.IsNullOrEmpty(databaseName) ? SPDatabaseParameterOptions.GenerateUniqueName : SPDatabaseParameterOptions.None);
		return SPDatabaseParameters.CreateParameters(initialCatalog, dataSource, sqlAuthUserName, sqlAuthPassword, null, options);
	}

	internal void EnsureApplicationAccess(string userName)
	{
		SqlDatabaseManager sqlDatabaseManager = SqlDatabaseManager.FromConnectionString(base.DatabaseConnectionString);
		try
		{
			if (!sqlDatabaseManager.HasAccess(userName))
			{
				sqlDatabaseManager.GrantAccess(userName);
			}
			if (!IsRoleMember(userName, "db_owner"))
			{
				sqlDatabaseManager.AddRoleMember("db_owner", userName);
			}
		}
		catch
		{
			ULS.SendTraceTag(315670u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Failed to grant access to application pool account. Ignore this message if using SQL authentication.");
			if (string.IsNullOrEmpty(base.Username))
			{
				throw;
			}
		}
	}

	internal static bool IsDatabaseValid(string databaseName, string databaseServer, out string errorMessage)
	{
		bool result = true;
		errorMessage = string.Empty;
		List<MetadataWebServiceApplication> applications = MetadataWebServiceApplication.GetApplications();
		foreach (MetadataWebServiceApplication item in applications)
		{
			if (!string.IsNullOrEmpty(item.DatabaseName) && !string.IsNullOrEmpty(item.DatabaseServer) && item.DatabaseName.Equals(databaseName, StringComparison.OrdinalIgnoreCase) && item.DatabaseServer.Equals(databaseServer, StringComparison.OrdinalIgnoreCase))
			{
				result = false;
				errorMessage = Resources.GetFormattedString("ErrorDatabaseCannotBeShared", item.Name);
				break;
			}
		}
		return result;
	}

	internal void SetAuthenticationMode(string sqlAuthUserName, string sqlAuthPassword)
	{
		if (string.IsNullOrEmpty(sqlAuthUserName))
		{
			sqlAuthUserName = null;
		}
		if (string.IsNullOrEmpty(sqlAuthPassword))
		{
			sqlAuthPassword = null;
		}
		base.Username = sqlAuthUserName;
		base.Password = sqlAuthPassword;
	}

	internal DatabaseStatus GetDatabaseStatus()
	{
		DatabaseStatus result = DatabaseStatus.Invalid;
		if (!base.Exists)
		{
			result = DatabaseStatus.NotExisting;
		}
		else if (IsEmpty())
		{
			result = DatabaseStatus.Empty;
		}
		else if (ContainsValidSchema())
		{
			result = DatabaseStatus.ContainingValidSchema;
		}
		return result;
	}

	internal bool ContainsValidSchema()
	{
		TaxonomyDatabaseAdapter adapterForServiceDatabase = TaxonomyDatabaseMapperBase.GetAdapterForServiceDatabase(this);
		return adapterForServiceDatabase.ContainsValidSchema();
	}

	private static MetadataWebServiceDatabase CreateOrAttachDatabase(SPDatabaseParameters databaseParameters)
	{
		SPDatabaseServiceInstance serviceInstance = databaseParameters.EnsureServiceInstance();
		MetadataWebServiceDatabase metadataWebServiceDatabase = new MetadataWebServiceDatabase(databaseParameters.Database, serviceInstance);
		metadataWebServiceDatabase.Username = databaseParameters.Username;
		metadataWebServiceDatabase.Password = databaseParameters.Password;
		metadataWebServiceDatabase.NeedsUpgrade = true;
		if (metadataWebServiceDatabase.Exists)
		{
			metadataWebServiceDatabase.Update(ensure: true);
		}
		else
		{
			metadataWebServiceDatabase.Update();
		}
		return metadataWebServiceDatabase;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override void AddBackupObjects(SPBackupRestoreObject parent)
	{
		CommonUtilities.ConfirmNotNull(parent, "parent");
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", Resources.GetString("ServiceApplicationDatabaseName"));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", Resources.GetString("ServiceApplicationDatabaseDescription"));
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	public override bool OnRestore(object sender, SPRestoreInformation info)
	{
		CommonUtilities.ConfirmNotNull(info, "info");
		if (base.OnRestore(sender, info))
		{
			info.Parent.Information.SetParameter("DatabaseId", base.Id.ToString());
			info.Log(SPBackupRestoreLogSeverity.Verbose, Resources.GetFormattedString("BRGetDatabaseId", base.Id.ToString()));
			return true;
		}
		return false;
	}
}
