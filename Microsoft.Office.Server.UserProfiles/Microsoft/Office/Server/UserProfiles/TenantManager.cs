using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;

namespace Microsoft.Office.Server.UserProfiles;

internal class TenantManager
{
	internal enum ResourceOperationType
	{
		Delete,
		Provision,
		Attach,
		Detach,
		Notify
	}

	private Microsoft.Office.Server.Administration.UserProfileApplication profileApplication;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy profileApplicationProxy;

	private static bool AreTagsAndNotesDeprecated => VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.TagsAndNotesDeprecation);

	public static bool IsUPABackgroundOperationsJobDeleteTenantFlightEnabled => Microsoft.Office.Server.Administration.UserProfileApplication.IsFlightEnabled(ExpFeatureId.UPABackgroundOperationsJobDeleteTenant);

	public bool IsLocalApplication => profileApplication != null;

	public string LogIdentifier
	{
		get
		{
			if (IsLocalApplication)
			{
				return string.Format(CultureInfo.InvariantCulture, "User Profile Application [Id={0}]", new object[1] { profileApplication.Id });
			}
			return string.Format(CultureInfo.InvariantCulture, "User Profile Application Proxy [Id={0}]", new object[1] { profileApplicationProxy.Id });
		}
	}

	public Guid Identifier
	{
		get
		{
			if (!IsLocalApplication)
			{
				return profileApplicationProxy.Id;
			}
			return profileApplication.Id;
		}
	}

	public TenantManager(Microsoft.Office.Server.Administration.UserProfileApplication profileApplication)
	{
		if (profileApplication == null)
		{
			throw new ArgumentNullException("profileApplication");
		}
		this.profileApplication = profileApplication;
	}

	public TenantManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy profileApplicationProxy)
	{
		if (profileApplicationProxy == null)
		{
			throw new ArgumentNullException("profileApplicationProxy");
		}
		Microsoft.Office.Server.Administration.UserProfileApplication application = null;
		if (profileApplicationProxy.TryGetUserProfileApplication(out application))
		{
			profileApplication = application;
		}
		this.profileApplicationProxy = profileApplicationProxy;
	}

	internal void Add(Guid partitionId)
	{
		if (partitionId == Guid.Empty)
		{
			throw new ArgumentNullException("partitionId");
		}
		if (partitionId == SPServiceApplicationUtilities.DefaultPartitionId)
		{
			ULS.SendTraceTag(6554208u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Adding default partition [Id={0}] is not supported.", partitionId);
			throw new NotSupportedException();
		}
		string text = "dbo";
		bool isDefaultSchema = false;
		string profileDbSchemaName;
		SqlSession profileDatabaseSqlSessionForNewTenant = GetProfileDatabaseSqlSessionForNewTenant(partitionId, out profileDbSchemaName);
		SqlSession socialDatabaseSqlSession = GetSocialDatabaseSqlSession();
		try
		{
			if (!AreTagsAndNotesDeprecated)
			{
				AddPartitionedData(partitionId, socialDatabaseSqlSession, text, isDefaultSchema: true);
			}
			AddPartitionedData(partitionId, profileDatabaseSqlSessionForNewTenant, profileDbSchemaName, isDefaultSchema);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6554209u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error provisioning tenant for partition '{0}': {1}.", partitionId, ex);
			try
			{
				Remove(partitionId, profileDatabaseSqlSessionForNewTenant, profileDbSchemaName, socialDatabaseSqlSession, text, isDefaultSchema);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(6554210u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error cleaning up failed tenant provisioning for partition '{0}': {1}.", partitionId, ex2);
			}
			throw;
		}
	}

	internal void AddTenant(Guid partitionId)
	{
		if (partitionId == Guid.Empty)
		{
			throw new ArgumentNullException("partitionId");
		}
		if (partitionId == SPServiceApplicationUtilities.DefaultPartitionId)
		{
			ULS.SendTraceTag(7619860u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Adding default partition [Id={0}] is not supported.", partitionId);
			throw new NotSupportedException();
		}
		string profileDbSchemaName;
		SqlSession profileDatabaseSqlSessionForNewTenant = GetProfileDatabaseSqlSessionForNewTenant(partitionId, out profileDbSchemaName);
		try
		{
			AddTenantData(partitionId, profileDatabaseSqlSessionForNewTenant, profileDbSchemaName);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7619861u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error provisioning tenant for partition '{0}': {1}.", partitionId, ex);
			throw;
		}
	}

	internal void Remove(Guid partitionId)
	{
		if (partitionId == Guid.Empty)
		{
			throw new ArgumentNullException("partitionId");
		}
		if (partitionId == SPServiceApplicationUtilities.DefaultPartitionId)
		{
			ULS.SendTraceTag(6554211u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Removing default partition [Id={0}] is not supported.", partitionId);
			throw new NotSupportedException();
		}
		string socialDbSchemaName = "dbo";
		string profileDbSchemaName;
		bool isDefaultSchema;
		SqlSession profileDatabaseSqlSession = GetProfileDatabaseSqlSession(partitionId, out profileDbSchemaName, out isDefaultSchema);
		SqlSession socialDatabaseSqlSession = GetSocialDatabaseSqlSession();
		ULS.SendTraceTag(6554240u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Removing partition [Id={0}] from {1}.", partitionId, LogIdentifier);
		Remove(partitionId, profileDatabaseSqlSession, profileDbSchemaName, socialDatabaseSqlSession, socialDbSchemaName, isDefaultSchema);
		ULS.SendTraceTag(6554241u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Removed partition [Id={0}] from {1}.", partitionId, LogIdentifier);
	}

	internal void Remove(Guid partitionId, SqlSession profileDbSqlSession, string profileDbSchemaName, SqlSession socialDbSqlSession, string socialDbSchemaName, bool isDefaultSchema)
	{
		if (partitionId == Guid.Empty)
		{
			throw new ArgumentNullException("partitionId");
		}
		if (partitionId == SPServiceApplicationUtilities.DefaultPartitionId)
		{
			ULS.SendTraceTag(6554242u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Removing default partition [Id={0}] is not supported.", partitionId);
			throw new NotSupportedException();
		}
		if (profileDbSqlSession == null)
		{
			throw new ArgumentNullException("profileDbSqlSession");
		}
		if (socialDbSqlSession == null)
		{
			throw new ArgumentNullException("socialDbSqlSession");
		}
		if (IsUPABackgroundOperationsJobDeleteTenantFlightEnabled)
		{
			AddTenantOperationToQueue(profileDbSqlSession, profileDbSchemaName, partitionId, ResourceOperationType.Delete);
			try
			{
				if (!AreTagsAndNotesDeprecated)
				{
					DeletePartitionedData(partitionId, socialDbSqlSession, socialDbSchemaName, isDefaultSchema: true);
				}
				DeleteTenantData(partitionId, profileDbSqlSession, profileDbSchemaName);
				EndTenantOperationInQueue(profileDbSqlSession, profileDbSchemaName, partitionId, ResourceOperationType.Delete);
				return;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(6554243u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Failed to remove partition [Id={0}] from {1}: {2}", partitionId, LogIdentifier, ex.ToString());
				try
				{
					EndTenantOperationInQueue(profileDbSqlSession, profileDbSchemaName, partitionId, ResourceOperationType.Delete, ex);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(6554245u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error updating remove partition [Id={0}] from {1} operation status: {2}", partitionId, LogIdentifier, ex2.ToString());
				}
				throw;
			}
		}
		if (!AreTagsAndNotesDeprecated)
		{
			DeletePartitionedData(partitionId, socialDbSqlSession, socialDbSchemaName, isDefaultSchema: true);
		}
		DeletePartitionedData(partitionId, profileDbSqlSession, profileDbSchemaName, isDefaultSchema);
	}

	private SqlSession GetProfileDatabaseSqlSession(Guid partitionId, out string profileDbSchemaName, out bool isDefaultSchema)
	{
		SqlSession sqlSession = null;
		if (IsLocalApplication)
		{
			return profileApplication.GetProfileDatabaseSqlSession(partitionId, out profileDbSchemaName, out isDefaultSchema);
		}
		return profileApplicationProxy.GetProfileDatabaseSqlSession(partitionId, out profileDbSchemaName, out isDefaultSchema);
	}

	private SqlSession GetProfileDatabaseSqlSessionForNewTenant(Guid partitionId, out string profileDbSchemaName)
	{
		SqlSession sqlSession = null;
		if (IsLocalApplication)
		{
			return profileApplication.GetProfileDatabaseSqlSessionForNewTenant(partitionId, out profileDbSchemaName);
		}
		return profileApplicationProxy.GetProfileDatabaseSqlSessionForNewTenant(partitionId, out profileDbSchemaName);
	}

	private SqlSession GetSocialDatabaseSqlSession()
	{
		SqlSession sqlSession = null;
		if (IsLocalApplication)
		{
			return profileApplication.SocialDatabase.SqlSession;
		}
		return profileApplicationProxy.SocialDBSqlSession;
	}

	private void AddTenantOperationToQueue(SqlSession session, string schemaName, Guid partitionId, ResourceOperationType operationType)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(schemaName, "AddOperationToDirectoryObjectQueue");
		sqlCommand.Parameters.Add("@PartitionId", SqlDbType.UniqueIdentifier).Value = partitionId;
		sqlCommand.Parameters.Add("@DirectoryObjectType", SqlDbType.TinyInt).Value = 4;
		sqlCommand.Parameters.Add("@Id", SqlDbType.UniqueIdentifier).Value = partitionId;
		sqlCommand.Parameters.Add("@LocalDirectoryObjectId", SqlDbType.UniqueIdentifier).Value = Identifier;
		sqlCommand.Parameters.Add("@OperationType", SqlDbType.TinyInt).Value = checked((byte)operationType);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("returnVal", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		DataTable dataTable = null;
		try
		{
			dataTable = new DataTable();
			dataTable.Locale = CultureInfo.InvariantCulture;
			dataTable.Columns.Add("Name", typeof(string));
			dataTable.Columns.Add("ValueType", typeof(string));
			dataTable.Columns.Add("Value", typeof(string));
			SqlParameter sqlParameter2 = sqlCommand.Parameters.AddWithValue("@Values", dataTable);
			sqlParameter2.SqlDbType = SqlDbType.Structured;
			session.ExecuteNonQuery(sqlCommand);
			int num = (int)sqlParameter.Value;
			if (num != 0)
			{
				ULS.SendTraceTag(6554246u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error adding [Operation={0}] for tenant [Id={1}]: {2}.", operationType, partitionId, num);
				throw new DataException();
			}
		}
		catch (SqlException ex)
		{
			if (ex.Number == 2627)
			{
				ULS.SendTraceTag(6554247u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "[Operation={0}] for tenant [Id={1}] is already in queue.", operationType, partitionId);
				return;
			}
			ULS.SendTraceTag(6554248u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SQL error adding [Operation={0}] for tenant [Id={1}]: {2}.", operationType, partitionId, ex.Number);
			throw;
		}
		finally
		{
			dataTable?.Dispose();
		}
	}

	private static void EndTenantOperationInQueue(SqlSession session, string schemaName, Guid partitionId, ResourceOperationType operationType)
	{
		EndTenantOperationInQueue(session, schemaName, partitionId, operationType, null);
	}

	private static void EndTenantOperationInQueue(SqlSession session, string schemaName, Guid partitionId, ResourceOperationType operationType, Exception ex)
	{
		bool flag = ex != null;
		object obj = null;
		int num = 0;
		bool flag2 = false;
		SqlException ex2 = ex as SqlException;
		if (ex == null)
		{
			obj = DBNull.Value;
		}
		else if (ex2 != null)
		{
			obj = string.Format(CultureInfo.InvariantCulture, "SQL Error {0}: {1}", new object[2] { ex2.Number, ex2 });
			num = ex2.Number;
			flag2 = num == -2 || num == 53 || num == 1205 || num == 4060 || num == 233 || num == 10052 || num == 10054 || num == 10060 || num == 10061;
		}
		else
		{
			obj = ex.ToString();
			num = ex.HResult;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(schemaName, "EndDirectoryObjectProcessing");
		sqlCommand.Parameters.Add("@PartitionId", SqlDbType.UniqueIdentifier).Value = partitionId;
		sqlCommand.Parameters.Add("@DirectoryObjectType", SqlDbType.TinyInt).Value = 4;
		sqlCommand.Parameters.Add("@Id", SqlDbType.UniqueIdentifier).Value = partitionId;
		sqlCommand.Parameters.Add("@OperationType", SqlDbType.TinyInt).Value = checked((byte)operationType);
		sqlCommand.Parameters.Add("@Status", SqlDbType.TinyInt).Value = (flag ? 1 : 0);
		sqlCommand.Parameters.Add("@ErrorCode", SqlDbType.Int).Value = num;
		sqlCommand.Parameters.Add("@IsTransient", SqlDbType.Bit).Value = flag2;
		sqlCommand.Parameters.Add("@Exception", SqlDbType.NVarChar, 2048).Value = (flag ? obj : DBNull.Value);
		sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		try
		{
			session.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex3)
		{
			ULS.SendTraceTag(6554252u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error ending processing Tenant [Id={0}]. SQL error {1}: {2}", partitionId, ex3.Number, ex3);
			throw;
		}
	}

	private static void AddPartitionedData(Guid partitionID, SqlSession sqlSession, string schemaName, bool isDefaultSchema)
	{
		HashSet<string> hashSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
		hashSet.Add("PropertyListLoc");
		List<string> filteredPartitionedTabledNames = GetFilteredPartitionedTabledNames(GetPartitionedTableNames(sqlSession, schemaName, isDefaultSchema, forDeletion: false), hashSet);
		ExecutePerPartitionedTableSproc(filteredPartitionedTabledNames, partitionID, sqlSession, schemaName, isDefaultSchema, "proc_Admin_SetupPartitionedData");
	}

	private static void AddTenantData(Guid partitionID, SqlSession sqlSession, string schemaName)
	{
		ExecutePerTenantTableSproc(partitionID, sqlSession, schemaName, "proc_Admin_SetupTenantData");
	}

	private static void DeletePartitionedData(Guid partitionId, SqlSession sqlSession, string schemaName, bool isDefaultSchema)
	{
		string scenarioName = "DeletePartitioneData_DeletePartitionedData";
		uint startTag = TaggingUtilities.ReserveTag(6554253u);
		uint successTag = TaggingUtilities.ReserveTag(6554254u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6554255u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionID", partitionId);
		ULS.SendTraceTag(6554256u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Removing partition [Id={0}] from [{1}].", partitionId, sqlSession.ConnectionString);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		List<string> tableNames = GetPartitionedTableNames(sqlSession, schemaName, isDefaultSchema, forDeletion: true);
		if (IsUPABackgroundOperationsJobDeleteTenantFlightEnabled)
		{
			HashSet<string> hashSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
			hashSet.Add("DirectoryObjectQueue");
			hashSet.Add("DirectoryObjectQueueValues");
			hashSet.Add("TenantStateQueue");
			tableNames = GetFilteredPartitionedTabledNames(tableNames, hashSet);
		}
		uint num = 1u;
		while (true)
		{
			try
			{
				ExecutePerPartitionedTableSproc(tableNames, partitionId, sqlSession, schemaName, isDefaultSchema, "proc_Admin_DeletePartitionedData");
				sPReliabilityMonitor.Success(dictionary);
				break;
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(6554257u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "[{0}/{1}] Failed to delete partitioned data. SQL error {2}: {3}", num, 10u, ex.Number, ex);
				num = checked(num + 1);
				if (num > 10)
				{
					string message = string.Format(CultureInfo.InvariantCulture, "DeletePartitionedData: Call to proc_Admin_DeletePartitionedData for partitionID [Id={0}] failed. SQL error {1}: {2}", new object[3] { partitionId, ex.Number, ex });
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6554258u), message, dictionary);
					throw;
				}
			}
		}
	}

	private static void DeleteTenantData(Guid partitionId, SqlSession sqlSession, string schemaName)
	{
		string scenarioName = "DeleteTenantData_DeleteTenantData";
		uint startTag = TaggingUtilities.ReserveTag(7619862u);
		uint successTag = TaggingUtilities.ReserveTag(7619863u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(7619864u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionID", partitionId);
		ULS.SendTraceTag(7619865u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Removing partition [Id={0}] from [{1}].", partitionId, sqlSession.ConnectionString);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		uint num = 1u;
		uint num2 = 15u;
		while (true)
		{
			try
			{
				ExecutePerTenantTableSproc(partitionId, sqlSession, schemaName, "proc_Admin_DeleteTenantData");
				sPReliabilityMonitor.Success(dictionary);
				break;
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(7619866u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "[{0}/{1}] Failed to delete partitioned data. SQL error {2}: {3}", num, num2, ex.Number, ex);
				if ((num = checked(num + 1)) > num2)
				{
					string message = string.Format(CultureInfo.InvariantCulture, "DeleteTenantData: Call to proc_Admin_DeleteTenantData for partitionID [Id={0}] failed. SQL error {1}: {2}", new object[3] { partitionId, ex.Number, ex });
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7619867u), message, dictionary);
					throw;
				}
				Thread.Sleep(5000);
			}
		}
	}

	private static List<string> GetPartitionedTableNames(SqlSession sqlSession, string schemaName, bool isDefaultSchema, bool forDeletion)
	{
		List<string> list = new List<string>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(schemaName, "proc_Admin_ListPartitionedTables");
			sqlCommand.Parameters.Add("@forDeletion", SqlDbType.Bit).Value = forDeletion;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			if (!isDefaultSchema)
			{
				sqlCommand.Parameters.Add("@schemaName", SqlDbType.NVarChar, 128).Value = schemaName;
			}
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				int ordinal = sqlDataReader.GetOrdinal("TableName");
				while (sqlDataReader.Read())
				{
					list.Add(sqlDataReader.GetString(ordinal));
				}
			}
		}
		return list;
	}

	private static void ExecutePerPartitionedTableSproc(List<string> tableNames, Guid partitionId, SqlSession sqlSession, string schemaName, bool isDefaultSchema, string sprocName)
	{
		string scenarioName = "DeletePartitioneData_ExecutePerPartitionedTableSproc";
		uint startTag = TaggingUtilities.ReserveTag(6554260u);
		uint successTag = TaggingUtilities.ReserveTag(6554261u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6554262u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionID", partitionId);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		foreach (string tableName in tableNames)
		{
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(schemaName, sprocName);
			sqlCommand.CommandTimeout = 300;
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionId;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@tableName", SqlDbType.NVarChar, 517).Value = tableName;
			if (!isDefaultSchema)
			{
				sqlCommand.Parameters.Add("@schemaName", SqlDbType.NVarChar, 128).Value = schemaName;
			}
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.ReturnValue;
			using TransactionalSqlSession transactionalSqlSession = TransactionalSqlSession.GetSession(sqlSession.ConnectionString, allowCommit: true);
			try
			{
				transactionalSqlSession.ExecuteNonQuery(sqlCommand);
				if ((int)sqlParameter.Value != 0)
				{
					string text = string.Format(CultureInfo.InvariantCulture, "Error executing per partitioned table sproc '{0}' on table '{1}' for partition '{2}' [error:{3}].", sprocName, tableName, partitionId, sqlParameter.Value);
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6554263u), text, dictionary);
					ULS.SendTraceTag(6554264u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
					throw new InvalidOperationException();
				}
				transactionalSqlSession.Commit();
			}
			catch (Exception ex)
			{
				string text2 = string.Format(CultureInfo.InvariantCulture, "Error executing per partitioned table sproc '{0}' on table '{1}' for partition '{2}': {3}", sprocName, tableName, partitionId, ex);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6554265u), text2, dictionary);
				ULS.SendTraceTag(6554266u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text2);
				try
				{
					transactionalSqlSession.Rollback();
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(6554267u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Error rolling back transaction for per partitioned table sproc '{0}' on table '{1}' for partition '{2}': {3}.", sprocName, tableName, partitionId, ex2);
				}
				throw;
			}
		}
		sPReliabilityMonitor.Success(dictionary);
	}

	private static void ExecutePerTenantTableSproc(Guid partitionId, SqlSession sqlSession, string schemaName, string sprocName)
	{
		string scenarioName = "ExecutePerTenant_ExecutePerTenantTableSproc";
		uint startTag = TaggingUtilities.ReserveTag(7619868u);
		uint successTag = TaggingUtilities.ReserveTag(7619869u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(7619870u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("PartitionID", partitionId);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(schemaName, sprocName);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionId;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				sqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (Exception ex)
			{
				string text = string.Format(CultureInfo.InvariantCulture, "Error executing per tenant table sproc '{0}' for partition '{1}': {2}", new object[3] { sprocName, partitionId, ex });
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7619871u), text, dictionary);
				ULS.SendTraceTag(7619872u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
				throw;
			}
		}
		sPReliabilityMonitor.Success(dictionary);
	}

	private static List<string> GetFilteredPartitionedTabledNames(List<string> tableNames, HashSet<string> tableNameFilters)
	{
		if (tableNames == null || tableNames.Count == 0 || tableNameFilters == null || tableNameFilters.Count == 0)
		{
			return tableNames;
		}
		List<string> list = new List<string>(tableNames.Count);
		foreach (string tableName in tableNames)
		{
			if (string.IsNullOrEmpty(tableName))
			{
				list.Add(tableName);
				continue;
			}
			string text = null;
			int num = tableName.LastIndexOf('.');
			text = ((num >= 0) ? tableName.Substring(checked(num + 1)) : tableName);
			text = text.Trim('[', ']');
			if (!tableNameFilters.Contains(text))
			{
				list.Add(tableName);
			}
		}
		return list;
	}
}
