using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Administration;

[Guid("EF7B51D9-01E5-4475-B0E9-D3EA85F9C6DF")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SynchronizationDatabase : Microsoft.Office.Server.Administration.BaseDatabase
{
	private const string EnableServiceBrokerCommand = "\r\nIF (SELECT is_broker_enabled FROM sys.databases WHERE name = '{0}') = 0\r\nBEGIN\r\n    SET DEADLOCK_PRIORITY HIGH\r\n    ALTER DATABASE [{0}] SET SINGLE_USER WITH ROLLBACK IMMEDIATE\r\n    BEGIN TRY\r\n        BEGIN TRY\r\n            ALTER DATABASE [{0}] SET ENABLE_BROKER\r\n        END TRY\r\n        BEGIN CATCH\r\n            ALTER DATABASE [{0}] SET NEW_BROKER\r\n        END CATCH\r\n        ALTER DATABASE [{0}] SET MULTI_USER\r\n    END TRY\r\n    BEGIN CATCH\r\n        DECLARE @ErrorMessage NVARCHAR(4000)\r\n        SELECT @ErrorMessage = ERROR_MESSAGE()\r\n        ALTER DATABASE [{0}] SET MULTI_USER\r\n        RAISERROR (@ErrorMessage, 16, 1)\r\n    END CATCH\r\nEND\r\n";

	private const int CommandTimeout = 1200;

	internal bool? UpgradedDB { get; set; }

	public SynchronizationDatabase()
	{
	}

	internal SynchronizationDatabase(SPDatabaseParameters parameters)
		: base(parameters)
	{
	}

	public override void Provision()
	{
		if (base.Status != SPObjectStatus.Online)
		{
			if (SPObjectStatus.Provisioning != base.Status)
			{
				base.Status = SPObjectStatus.Provisioning;
				Update();
			}
			SqlDatabaseManager sqlDatabaseManager = SqlDatabaseManager.FromConnectionString(base.DatabaseConnectionString);
			if (!sqlDatabaseManager.Exists)
			{
				ULS.SendTraceTag(942945142u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Starting schema provisioning of SynchronizationDatabase '{0}'", base.Name);
				Dictionary<DatabaseOptions, bool> dictionary = new Dictionary<DatabaseOptions, bool>(3);
				dictionary.Add(DatabaseOptions.AutoClose, value: false);
				dictionary.Add(DatabaseOptions.ArithAbort, value: true);
				dictionary.Add(DatabaseOptions.TruncLogOnChkpt, value: true);
				SPDatabase.Provision(base.DatabaseConnectionString, SPUtility.GetCurrentGenericSetupPath("Template\\SQL\\SPS\\drop_procs.sql"), dictionary);
			}
			if (sqlDatabaseManager.IsEmpty)
			{
				EnableServiceBroker();
				NeedsUpgrade = false;
				ULS.SendTraceTag(942945143u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Finished schema provisioning of SynchronizationDatabase '{0}'", base.Name);
				UpgradedDB = false;
			}
			else
			{
				ULS.SendTraceTag(942945144u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Starting schema evaluation of existing SynchronizationDatabase '{0}'", base.Name);
				UpgradedDB = true;
			}
			base.Status = SPObjectStatus.Online;
			Update();
		}
	}

	internal void EnableServiceBroker()
	{
		try
		{
			SqlSession sqlSession = new SqlSession(base.DatabaseConnectionString);
			if (sqlSession.IsSqlAzure)
			{
				ULS.SendTraceTag(1801992057u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Can't enable service broker for the synchronization database since this is a SQL Azure database.");
				return;
			}
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandTimeout = 1200;
			sqlCommand.CommandText = string.Format(CultureInfo.InvariantCulture, "\r\nIF (SELECT is_broker_enabled FROM sys.databases WHERE name = '{0}') = 0\r\nBEGIN\r\n    SET DEADLOCK_PRIORITY HIGH\r\n    ALTER DATABASE [{0}] SET SINGLE_USER WITH ROLLBACK IMMEDIATE\r\n    BEGIN TRY\r\n        BEGIN TRY\r\n            ALTER DATABASE [{0}] SET ENABLE_BROKER\r\n        END TRY\r\n        BEGIN CATCH\r\n            ALTER DATABASE [{0}] SET NEW_BROKER\r\n        END CATCH\r\n        ALTER DATABASE [{0}] SET MULTI_USER\r\n    END TRY\r\n    BEGIN CATCH\r\n        DECLARE @ErrorMessage NVARCHAR(4000)\r\n        SELECT @ErrorMessage = ERROR_MESSAGE()\r\n        ALTER DATABASE [{0}] SET MULTI_USER\r\n        RAISERROR (@ErrorMessage, 16, 1)\r\n    END CATCH\r\nEND\r\n", new object[1] { base.Name });
			sqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (Exception ex)
		{
			SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(base.DatabaseConnectionString);
			ULS.SendTraceTag(1731277876u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "Failed to set the new Service Broker on database {0} on server {1}. Exception: {2}", sqlConnectionStringBuilder.InitialCatalog, sqlConnectionStringBuilder.DataSource, ex.Message);
			throw;
		}
	}

	internal static string CreateASCIIName()
	{
		return "UserProfileApplication_SyncDB_" + Guid.NewGuid().ToString();
	}

	internal static string EnsureASCIIName(string syncDBName)
	{
		string result = CreateASCIIName();
		if (string.IsNullOrEmpty(syncDBName))
		{
			return result;
		}
		string text = Encoding.ASCII.GetString(Encoding.ASCII.GetBytes(syncDBName));
		if (text.CompareTo(syncDBName) == 0)
		{
			return syncDBName;
		}
		return result;
	}
}
