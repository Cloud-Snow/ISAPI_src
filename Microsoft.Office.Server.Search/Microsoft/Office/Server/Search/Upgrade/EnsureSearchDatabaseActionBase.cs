using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Server.Search.Upgrade;

internal abstract class EnsureSearchDatabaseActionBase : Microsoft.Office.Server.Search.Upgrade.SearchServiceApplicationAction
{
	protected bool TryCreateDatabase(SPDatabaseParameters parameters)
	{
		SqlDatabaseManager sqlDatabaseManager = new SqlDatabaseManager(parameters.Server, parameters.Database, parameters.Username, parameters.Password);
		bool result = true;
		try
		{
			if (!sqlDatabaseManager.Exists)
			{
				base.Log.DebugTag(2474257u, "Creating database '{0}'.", sqlDatabaseManager.FullName);
				sqlDatabaseManager.Create(SqlCollation.Latin1_General_CI_AS_KS_WS);
			}
		}
		catch (SqlException)
		{
			result = false;
		}
		return result;
	}

	protected SPDatabaseParameters GetDatabaseParameters(string whatDatabase)
	{
		SPWebService contentService = SPWebService.ContentService;
		string defaultDatabaseUsername = contentService.DefaultDatabaseUsername;
		string defaultDatabasePassword = contentService.DefaultDatabasePassword;
		string name = string.Format(CultureInfo.InvariantCulture, "Search{0}DBConnectionString", new object[1] { whatDatabase });
		string property = base.SPSequence.GetProperty(name);
		bool flag = !string.IsNullOrEmpty(property);
		string dataSource;
		string initialCatalog;
		if (!flag)
		{
			dataSource = contentService.DefaultDatabaseInstance.NormalizedDataSource;
			initialCatalog = string.Format(CultureInfo.InvariantCulture, "{0}_{1}DB", new object[2]
			{
				base.SearchApplication.Name,
				whatDatabase
			});
		}
		else
		{
			base.Log.DebugTag(2474258u, string.Format(CultureInfo.InvariantCulture, "Using pre-created search {1} database: {0}", new object[2] { property, whatDatabase }));
			SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(property);
			dataSource = sqlConnectionStringBuilder.DataSource;
			initialCatalog = sqlConnectionStringBuilder.InitialCatalog;
		}
		SPDatabaseParameters sPDatabaseParameters = SPDatabaseParameters.CreateParameters(initialCatalog, dataSource, defaultDatabaseUsername, defaultDatabasePassword, null, (!flag) ? SPDatabaseParameterOptions.GenerateUniqueName : SPDatabaseParameterOptions.None);
		if (!flag && !TryCreateDatabase(sPDatabaseParameters))
		{
			string text = string.Format(CultureInfo.InvariantCulture, "Cannot create search {0} database; use config xml to specify connection string of pre-created database", new object[1] { whatDatabase });
			base.Log.ErrorTag(2474259u, text);
			throw new SPUpgradeException(text);
		}
		return sPDatabaseParameters;
	}
}
