using System;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.ActivityFeed;

internal class ActivityFeedSchemaMapping
{
	internal string ColumnName;

	internal string SProcParam;

	internal Microsoft.Office.Server.ActivityFeed.WriteParameterType ColumnWriteBehavior;

	internal SqlDbType DatabaseType;

	internal int Size;

	internal MethodInfo GetMethod;

	internal ActivityFeedSchemaMapping(string columnName, string sprocParam, Microsoft.Office.Server.ActivityFeed.WriteParameterType columnWriteBehavior, SqlDbType databaseType, int size, MethodInfo getMethod)
	{
		ColumnName = columnName;
		SProcParam = sprocParam;
		ColumnWriteBehavior = columnWriteBehavior;
		DatabaseType = databaseType;
		Size = size;
		GetMethod = getMethod;
	}

	internal static SqlDataReader CallGet(Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] mapping, int[] colPos, object[] colVal, string sproc, ActivityManager mngr)
	{
		if (mapping == null || mapping.Length <= 0)
		{
			throw new ArgumentNullException("mapping");
		}
		if (colPos == null || colPos.Length <= 0)
		{
			throw new ArgumentNullException("colPos");
		}
		if (colVal == null || colVal.Length <= 0)
		{
			throw new ArgumentNullException("colVal");
		}
		if (string.IsNullOrEmpty(sproc))
		{
			throw new ArgumentNullException("sproc");
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = mngr.m_UPAProxy.GetProfileDatabaseSqlSession(mngr.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, sproc);
		for (int i = 0; i < colPos.Length; i = checked(i + 1))
		{
			if (string.IsNullOrEmpty(mapping[colPos[i]].ColumnName) || string.IsNullOrEmpty(mapping[colPos[i]].SProcParam))
			{
				throw new InvalidFeedSchemaMappingException("mapping[" + colPos[i].ToString(CultureInfo.InvariantCulture.NumberFormat) + "]");
			}
			if (colVal[i] == null)
			{
				throw new InvalidFeedSchemaMappingException("colVal[" + i.ToString(CultureInfo.InvariantCulture.NumberFormat) + "]");
			}
			if (mapping[colPos[i]].Size == -1)
			{
				sqlCommand.Parameters.Add(mapping[colPos[i]].SProcParam, mapping[colPos[i]].DatabaseType).Value = colVal[i];
			}
			else
			{
				sqlCommand.Parameters.Add(mapping[colPos[i]].SProcParam, mapping[colPos[i]].DatabaseType, mapping[colPos[i]].Size).Value = colVal[i];
			}
		}
		sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		try
		{
			return profileDatabaseSqlSession.ExecuteReader(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1698183480u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityFeedSchemaMapping Exception: {0}: {1}", sqlCommand.Parameters["@CorrelationId"].Value.ToString(), ex);
			throw new InvalidGetOperationException("ActivityFeedSchemaMapping Exception", ex);
		}
	}

	internal static bool TryGetValue(SqlDataReader reader, int colOrd, out object readerVal)
	{
		if (reader == null)
		{
			throw new ArgumentNullException("reader");
		}
		try
		{
			readerVal = reader[colOrd];
		}
		catch (IndexOutOfRangeException)
		{
			readerVal = null;
		}
		if (readerVal == null || readerVal == DBNull.Value)
		{
			return false;
		}
		return true;
	}

	internal static void ParseValue<T>(SqlDataReader reader, int colOrd, ref T value)
	{
		if (TryGetValue(reader, colOrd, out var readerVal))
		{
			value = (T)readerVal;
		}
	}

	internal static void DeleteOne(Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] mapping, object obj, string sproc, ActivityManager mngr)
	{
		if (obj == null)
		{
			throw new ArgumentNullException("obj");
		}
		if (mapping == null || mapping.Length <= 0)
		{
			throw new ArgumentNullException("mapping");
		}
		if (string.IsNullOrEmpty(sproc))
		{
			throw new ArgumentNullException("sproc");
		}
		SPUtility.ValidateFormDigest();
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = mngr.m_UPAProxy.GetProfileDatabaseSqlSession(mngr.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, sproc);
		for (int i = 0; i < mapping.Length; i = checked(i + 1))
		{
			if ((mapping[i].ColumnWriteBehavior & Microsoft.Office.Server.ActivityFeed.WriteParameterType.DeleteOnly) != Microsoft.Office.Server.ActivityFeed.WriteParameterType.Never)
			{
				if (string.IsNullOrEmpty(mapping[i].ColumnName) || string.IsNullOrEmpty(mapping[i].SProcParam) || mapping[i].GetMethod == null)
				{
					throw new InvalidFeedSchemaMappingException("mapping[" + i.ToString(CultureInfo.InvariantCulture.NumberFormat) + "]");
				}
				object obj2 = mapping[i].GetMethod.Invoke(obj, null);
				if (obj2 == null)
				{
					throw new InvalidDeleteOperationException(mapping[i].ColumnName);
				}
				if (mapping[i].Size == -1)
				{
					sqlCommand.Parameters.Add(mapping[i].SProcParam, mapping[i].DatabaseType).Value = obj2;
				}
				else
				{
					sqlCommand.Parameters.Add(mapping[i].SProcParam, mapping[i].DatabaseType, mapping[i].Size).Value = obj2;
				}
			}
		}
		sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1698183481u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityManager.ActivityFeedSchemaMapping Exception: {0}: {1}", sqlCommand.Parameters["@CorrelationId"].Value.ToString(), ex);
			throw new InvalidDeleteOperationException("ActivityManager.ActivityFeedSchemaMapping Exception", ex);
		}
	}

	internal static void InsertOrUpdateOne(Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping[] mapping, object obj, string sproc, ActivityManager mngr, bool isInsert)
	{
		if (obj == null)
		{
			throw new ArgumentNullException("obj");
		}
		if (mapping == null || mapping.Length <= 0)
		{
			throw new ArgumentNullException("mapping");
		}
		if (string.IsNullOrEmpty(sproc))
		{
			throw new ArgumentNullException("sproc");
		}
		SPUtility.ValidateFormDigest();
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = mngr.m_UPAProxy.GetProfileDatabaseSqlSession(mngr.PartitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, sproc);
		for (int i = 0; i < mapping.Length; i = checked(i + 1))
		{
			if (isInsert)
			{
				if ((mapping[i].ColumnWriteBehavior & Microsoft.Office.Server.ActivityFeed.WriteParameterType.InsertOnly) == 0)
				{
					continue;
				}
			}
			else if ((mapping[i].ColumnWriteBehavior & Microsoft.Office.Server.ActivityFeed.WriteParameterType.UpdateOnly) == 0)
			{
				continue;
			}
			if (string.IsNullOrEmpty(mapping[i].ColumnName) || string.IsNullOrEmpty(mapping[i].SProcParam) || mapping[i].GetMethod == null)
			{
				throw new InvalidFeedSchemaMappingException("mapping[" + i.ToString(CultureInfo.InvariantCulture.NumberFormat) + "]");
			}
			object obj2 = mapping[i].GetMethod.Invoke(obj, null);
			if (obj2 != null)
			{
				if (mapping[i].Size == -1)
				{
					sqlCommand.Parameters.Add(mapping[i].SProcParam, mapping[i].DatabaseType).Value = obj2;
				}
				else
				{
					sqlCommand.Parameters.Add(mapping[i].SProcParam, mapping[i].DatabaseType, mapping[i].Size).Value = obj2;
				}
			}
		}
		sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1698183521u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ActivityManager.ActivityFeedSchemaMapping Exception: {0} : {1}", sqlCommand.Parameters["@CorrelationId"].Value.ToString(), ex);
			if (isInsert)
			{
				throw new InvalidCreateOperationException("ActivityManager.ActivityFeedSchemaMapping Exception", ex);
			}
			throw new InvalidUpdateOperationException("ActivityManager.ActivityFeedSchemaMapping Exception", ex);
		}
	}
}
