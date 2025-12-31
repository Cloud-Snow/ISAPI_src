using System;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml;
using Microsoft.Ceres.Common.Utils;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration.Topology;

public class SharePointConfigurationPersistenceLayer : ISharePointConfigurationPersistenceLayer
{
	private const int retryInterval = 5;

	private const int maxRetries = 60;

	private const int commandTimeout = 120;

	private TransactionalSqlSession transactionalSqlSession;

	private readonly string searchServiceApplicationName;

	public SharePointConfigurationPersistenceLayer(string searchServiceApplicationName)
	{
		this.searchServiceApplicationName = searchServiceApplicationName;
	}

	public long GetHighestVersionNumber(string nodeName, string configurationName)
	{
		return GetHighestVersionNumber(nodeName, configurationName, useTransactionalSession: false);
	}

	internal long GetHighestVersionNumber(string nodeName, string configurationName, bool useTransactionalSession)
	{
		long num = 0L;
		ULS.SendTraceTag(2127645u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Trying to get highest search component configuration version - {0}, {1}", nodeName, configurationName);
		SqlCommand sqlCommand = new SqlCommand("proc_MSS_GetHighestSearchConfigurationVersion");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandTimeout = 120;
		SqlCommand sqlCommand2 = sqlCommand;
		sqlCommand2.Parameters.Add(new SqlParameter("@ParamNodeName", nodeName));
		sqlCommand2.Parameters.Add(new SqlParameter("@ParamConfigurationName", configurationName));
		int num2 = 0;
		while (num2 < 60)
		{
			try
			{
				SqlSession sqlSession = (useTransactionalSession ? transactionalSqlSession : GetAdminDbSqlSession());
				using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand2);
				if (sqlDataReader.Read())
				{
					string text = sqlDataReader["MaxVersion"].ToString();
					if (!string.IsNullOrEmpty(text))
					{
						num = long.Parse(text);
					}
				}
			}
			catch (SqlException ex)
			{
				num2++;
				if (num2 < 60)
				{
					ULS.SendTraceTag(2127646u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Unable to get highest search component configuration version - {0}, {1}. Will retry after {2} seconds - {3}", nodeName, configurationName, 5, ex);
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
			break;
		}
		ULS.SendTraceTag(2127647u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Highest search component configuration version for {0}, {1} - {2}", nodeName, configurationName, num);
		return num;
	}

	public void PersistConfigurationToDatabase(string nodeName, long version, string configurationName, XmlDocument configuration)
	{
		StringWriter stringWriter = new StringWriter();
		XmlTextWriter w = new XmlTextWriter(stringWriter);
		configuration.WriteTo(w);
		string configuration2 = stringWriter.ToString();
		PersistConfigurationToDatabase(nodeName, version, configurationName, configuration2);
	}

	public void PersistConfigurationToDatabase(string nodeName, long version, string configurationName, string configuration)
	{
		using Stream configuration2 = StreamUtils.StringToStream(configuration);
		PersistConfigurationToDatabase(nodeName, version, configurationName, configuration2);
	}

	public void PersistConfigurationToDatabase(string nodeName, long version, string configurationName, Stream configuration)
	{
		string text;
		using (Stream stream = StreamUtils.CompressStream(configuration))
		{
			string hash = StreamUtils.ComputeHash(stream);
			text = GetSearchConfigurationId(hash);
			if (text == null)
			{
				text = Guid.NewGuid().ToString("N");
				PersistUniqueConfigurationToDatabase(text, stream, hash);
			}
			else
			{
				ULS.SendTraceTag(2127648u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Re-using existing similar configuration for - {0}, {1}, {2}", nodeName, version, configurationName);
			}
		}
		ULS.SendTraceTag(2127649u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Persisting configuration to SSA database - {0}, {1}, {2}", nodeName, version, configurationName);
		int num = 0;
		while (num < 60)
		{
			try
			{
				SqlCommand sqlCommand = new SqlCommand("proc_MSS_AddSearchConfiguration");
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.CommandTimeout = 120;
				SqlCommand sqlCommand2 = sqlCommand;
				sqlCommand2.Parameters.Add(new SqlParameter("@ParamNodeName", nodeName));
				sqlCommand2.Parameters.Add(new SqlParameter("@ParamVersion", version));
				sqlCommand2.Parameters.Add(new SqlParameter("@ParamConfigurationName", configurationName));
				sqlCommand2.Parameters.Add(new SqlParameter("@ParamConfigurationId", text));
				if (transactionalSqlSession == null)
				{
					throw new InvalidOperationException("Unable to complete operation, please check whether you have invoked BeginTransaction before invoking this method");
				}
				transactionalSqlSession.ExecuteNonQuery(sqlCommand2);
			}
			catch (SqlException ex)
			{
				num++;
				if (num < 60)
				{
					ULS.SendTraceTag(2127650u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Medium, "Unable to persist configuration to SSA database - will retry after {0} seconds {1}, {2}, {3} - {4}", 5, nodeName, version, configurationName, ex);
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
			break;
		}
		ULS.SendTraceTag(2127651u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Successfully persisted configuration to SSA database {0}, {1}, {2}", nodeName, version, configurationName);
	}

	public void BeginTransaction()
	{
		ULS.SendTraceTag(2127680u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Medium, "Create transactional Sql session to SSA database.");
		transactionalSqlSession = TransactionalSqlSession.GetSession(GetAdminDbConnectionString(), allowCommit: true, null, IsolationLevel.Serializable);
		transactionalSqlSession.MinimumCommandTimeout = 120;
		PersistConfigurationToDatabase("[Transaction]", 0L, string.Empty, string.Empty);
	}

	public void CommitTransaction()
	{
		if (transactionalSqlSession == null)
		{
			ULS.SendTraceTag(2127681u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Medium, "Transaction sql session is null, was BeginTransaction called before this?");
			return;
		}
		ULS.SendTraceTag(2127682u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Medium, "Commit pending transactions to SSA database.");
		transactionalSqlSession.Commit();
		transactionalSqlSession.Dispose();
	}

	public void RollbackTransaction()
	{
		if (transactionalSqlSession == null)
		{
			ULS.SendTraceTag(2127683u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Medium, "Transaction sql session is null, was BeginTransaction called before this?");
			return;
		}
		ULS.SendTraceTag(2127684u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Medium, "Rollback pending transactions to SSA database.");
		transactionalSqlSession.Rollback();
		transactionalSqlSession.Dispose();
	}

	public string RetrieveConfigurationFromDatabaseAsString(string nodeName, long version, string configurationName)
	{
		Stream value = RetrieveConfigurationFromDatabaseAsStream(nodeName, version, configurationName);
		return StreamUtils.StreamToString(value);
	}

	public Stream RetrieveConfigurationFromDatabaseAsStream(string nodeName, long version, string configurationName)
	{
		Stream stream = null;
		ULS.SendTraceTag(2127685u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Retrieving configuration from database - {0}, {1}, {2}", nodeName, version, configurationName);
		SqlCommand sqlCommand = new SqlCommand("proc_MSS_GetSearchConfiguration");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandTimeout = 120;
		SqlCommand sqlCommand2 = sqlCommand;
		sqlCommand2.Parameters.Add(new SqlParameter("@ParamNodeName", nodeName));
		sqlCommand2.Parameters.Add(new SqlParameter("@ParamVersion", version));
		sqlCommand2.Parameters.Add(new SqlParameter("@ParamConfigurationName", configurationName));
		int num = 0;
		while (num < 60)
		{
			try
			{
				using SqlDataReader sqlDataReader = GetAdminDbSqlSession().ExecuteReader(sqlCommand2);
				if (sqlDataReader.Read())
				{
					SqlBinary sqlBinary = sqlDataReader.GetSqlBinary(0);
					if (!sqlBinary.IsNull)
					{
						stream = StreamUtils.DecompressStream(new MemoryStream(sqlBinary.Value));
					}
				}
			}
			catch (SqlException ex)
			{
				num++;
				if (num < 60)
				{
					ULS.SendTraceTag(2127686u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Unable to retrieve configuration from SSA database - {0}, {1}, {2}. Will retry after {3} seconds - {4}", nodeName, version, configurationName, 5, ex);
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
			break;
		}
		ULS.SendTraceTag(2127687u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, (stream == null) ? "Configuration is null or empty - {0}, {1}, {2}" : "Successfully retrieved configuration from SSA database - {0}, {1}, {2}", nodeName, version, configurationName);
		return stream;
	}

	public void PurgeOldConfigurations(string nodeName, long maxVersionToPurge)
	{
		ULS.SendTraceTag(2127688u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Purging old configurations from database - {0}, {1}", nodeName, maxVersionToPurge);
		try
		{
			if (maxVersionToPurge < 0)
			{
				return;
			}
			SqlCommand sqlCommand = new SqlCommand("proc_MSS_PurgeOldSearchConfigurations");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.CommandTimeout = 120;
			SqlCommand sqlCommand2 = sqlCommand;
			sqlCommand2.Parameters.Add(new SqlParameter("@ParamNodeName", nodeName));
			sqlCommand2.Parameters.Add(new SqlParameter("@ParamMaxVersion", maxVersionToPurge));
			GetAdminDbSqlSession().ExecuteNonQuery(sqlCommand2);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2127689u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Unable to purge old configurations from database {0}, {1} - {2}", nodeName, maxVersionToPurge, ex);
		}
		ULS.SendTraceTag(2127690u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Purged older configurations from database - {0}, {1}", nodeName, maxVersionToPurge);
	}

	internal void CleanTables()
	{
		ULS.SendTraceTag(2127691u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Cleaning the configuration tables completely.");
		SqlCommand sqlCommand = new SqlCommand("proc_MSS_CleanSearchConfigurations");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandTimeout = 120;
		SqlCommand command = sqlCommand;
		int num = 0;
		while (num < 60)
		{
			try
			{
				GetAdminDbSqlSession().ExecuteNonQuery(command);
			}
			catch (SqlException ex)
			{
				num++;
				if (num < 60)
				{
					ULS.SendTraceTag(2127692u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Unable to clean search configuration tables. Will retry after {0} seconds - {1}", 5, ex);
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
			break;
		}
		ULS.SendTraceTag(2127693u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Cleaned search configuration tables successfully");
	}

	private string GetSearchConfigurationId(string hash)
	{
		string text = null;
		ULS.SendTraceTag(2127694u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Checking whether we already have a similar configuration saved - {0}", hash);
		SqlCommand sqlCommand = new SqlCommand("proc_MSS_GetSearchConfigurationId");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.CommandTimeout = 120;
		SqlCommand sqlCommand2 = sqlCommand;
		sqlCommand2.Parameters.Add(new SqlParameter("@ParamHash", hash));
		int num = 0;
		while (num < 60)
		{
			try
			{
				using SqlDataReader sqlDataReader = GetAdminDbSqlSession().ExecuteReader(sqlCommand2);
				if (sqlDataReader.Read())
				{
					text = sqlDataReader["ConfigurationId"].ToString();
					if (string.IsNullOrEmpty(text))
					{
						text = null;
					}
				}
			}
			catch (SqlException ex)
			{
				num++;
				if (num < 60)
				{
					ULS.SendTraceTag(2127695u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Unable to execute similar configuraiton query - {0}. Will retry after {1} seconds - {2}", hash, 5, ex);
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
			break;
		}
		ULS.SendTraceTag(2127696u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, (text == null) ? $"No similar configurations found for hash {hash}" : $"Similar configuration id - {text} found for hash - {hash}");
		return text;
	}

	private void PersistUniqueConfigurationToDatabase(string configurationId, Stream configurationStream, string hash)
	{
		ULS.SendTraceTag(2127697u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Persisting unique configuration to database - {0}, {1}", configurationId, hash);
		byte[] array = new byte[configurationStream.Length];
		configurationStream.Read(array, 0, array.Length);
		int num = 0;
		while (num < 60)
		{
			try
			{
				SqlCommand sqlCommand = new SqlCommand("proc_MSS_AddUniqueSearchConfiguration");
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.CommandTimeout = 120;
				SqlCommand sqlCommand2 = sqlCommand;
				sqlCommand2.Parameters.Add(new SqlParameter("@ParamConfigurationId", configurationId));
				sqlCommand2.Parameters.Add(new SqlParameter("@ParamHash", hash));
				SqlParameter sqlParameter = new SqlParameter("@ParamConfiguration", SqlDbType.VarBinary);
				sqlParameter.Value = array;
				SqlParameter value = sqlParameter;
				sqlCommand2.Parameters.Add(value);
				GetAdminDbSqlSession().ExecuteNonQuery(sqlCommand2);
			}
			catch (SqlException ex)
			{
				num++;
				if (num < 60)
				{
					ULS.SendTraceTag(2127698u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Medium, "Unable to persist unique configuration to database, will retry after {0} seconds - {1}, {2}, {3}", 5, configurationId, hash, ex);
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
			break;
		}
		ULS.SendTraceTag(2127699u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Verbose, "Peristed unique configuration to database {0}, {1}", configurationId, hash);
	}

	private SearchServiceApplication GetSearchServiceApplication()
	{
		SearchService service = SearchService.Service;
		if (service != null)
		{
			foreach (SPServiceApplication searchApplication in service.SearchApplications)
			{
				SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
				if (searchServiceApplication != null && searchServiceApplication.ApplicationName == searchServiceApplicationName)
				{
					return searchServiceApplication;
				}
			}
			return service.SearchApplications.OfType<SearchServiceApplication>().FirstOrDefault();
		}
		return null;
	}

	private string GetAdminDbConnectionString()
	{
		for (int i = 0; i < 60; i++)
		{
			SearchServiceApplication searchServiceApplication = GetSearchServiceApplication();
			if (searchServiceApplication != null)
			{
				SearchAdminDatabase searchAdminDatabase = searchServiceApplication.SearchAdminDatabase;
				if (searchAdminDatabase != null)
				{
					return searchAdminDatabase.DatabaseConnectionString;
				}
			}
			ULS.SendTraceTag(2127700u, ULSCat.msoulscat_SEARCH_Logs, ULSTraceLevel.Medium, "Unable to get connection string of admin database, will try after {0} seconds", 5);
			Thread.Sleep(5000);
		}
		throw new DatabaseException("Unable to get connection string of admin database");
	}

	private SqlSession GetAdminDbSqlSession()
	{
		string adminDbConnectionString = GetAdminDbConnectionString();
		SqlSession session = SqlSession.GetSession(adminDbConnectionString);
		session.MinimumCommandTimeout = 120;
		return session;
	}
}
