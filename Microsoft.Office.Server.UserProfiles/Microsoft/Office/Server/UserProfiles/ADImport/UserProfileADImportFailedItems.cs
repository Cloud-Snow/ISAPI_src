using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal static class UserProfileADImportFailedItems
{
	internal static void Add(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid dcId, bool fOUFiltered, Dictionary<Guid, string> items, bool isMultiTenant)
	{
		if (items.Count == 0)
		{
			return;
		}
		DateTime dateTime = DateTime.UtcNow.AddDays(upa.ActiveDirectoryImportOUFilterExpirationDays);
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upa.GetProfileDatabaseSqlSession(out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ADImportAddFailedItems");
		DataTable tvpProfileExportItems = Microsoft.Office.Server.Administration.UserProfileApplication.GetTvpProfileExportItems();
		foreach (KeyValuePair<Guid, string> item in items)
		{
			if (fOUFiltered)
			{
				if (isMultiTenant)
				{
					tvpProfileExportItems.Rows.Add(item.Key, dateTime, item.Value);
				}
			}
			else
			{
				tvpProfileExportItems.Rows.Add(item.Key, DBNull.Value, item.Value);
			}
		}
		sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@Items", SqlDbType.Structured);
		sqlParameter.Value = tvpProfileExportItems;
		sqlParameter.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpProfileExportItems]", new object[1] { dbSchema });
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1083418u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportFailedItems.Add: {0}.", ex);
			throw;
		}
	}

	internal static void Add(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid dcId, Dictionary<Guid, string> items)
	{
		if (items.Count == 0)
		{
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ADImportAddFailedItems");
		DataTable tvpProfileExportItems = Microsoft.Office.Server.Administration.UserProfileApplication.GetTvpProfileExportItems();
		foreach (KeyValuePair<Guid, string> item in items)
		{
			tvpProfileExportItems.Rows.Add(item.Key, DBNull.Value, item.Value);
		}
		sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@Items", SqlDbType.Structured);
		sqlParameter.Value = tvpProfileExportItems;
		sqlParameter.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpProfileExportItems]", new object[1] { dbSchema });
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(2471445u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportFailedItems.Add: {0}.", ex);
			throw;
		}
	}

	internal static List<Guid> Remove(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid dcId, List<Guid> itemIds, bool needRemovedItems)
	{
		if (itemIds.Count == 0)
		{
			return null;
		}
		List<Guid> list = new List<Guid>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = upa.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportRemoveFailedItems");
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
			DataTable tvpProfileExportItems = Microsoft.Office.Server.Administration.UserProfileApplication.GetTvpProfileExportItems();
			foreach (Guid itemId in itemIds)
			{
				tvpProfileExportItems.Rows.Add(itemId, DBNull.Value, DBNull.Value);
			}
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@Items", SqlDbType.Structured);
			sqlParameter.Value = tvpProfileExportItems;
			sqlParameter.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpProfileExportItems]", new object[1] { dbSchema });
			try
			{
				if (!needRemovedItems)
				{
					profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				}
				else
				{
					using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
					while (sqlDataReader.Read())
					{
						if (sqlDataReader["ItemId"] != null && sqlDataReader["ItemId"] != DBNull.Value)
						{
							list.Add((Guid)sqlDataReader["ItemId"]);
						}
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1083419u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportFailedItems.Remove: {0}.", ex);
				throw;
			}
		}
		return list;
	}

	internal static void RemoveAll(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid dcId)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upa.GetProfileDatabaseSqlSession(out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ADImportRemoveAllFailedItems");
		sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1083420u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportFailedItems.RemoveAll: {0}.", ex);
			throw;
		}
	}

	internal static List<Guid> GetItems(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid dcId)
	{
		List<Guid> list = new List<Guid>();
		List<Guid> list2 = new List<Guid>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = upa.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportGetFailedItems");
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				while (sqlDataReader.Read())
				{
					if (sqlDataReader["Expiration"] != null && sqlDataReader["Expiration"] != DBNull.Value)
					{
						DateTime dateTime = (DateTime)sqlDataReader["Expiration"];
						if (dateTime < DateTime.UtcNow)
						{
							list2.Add((Guid)sqlDataReader["ItemId"]);
							continue;
						}
					}
					list.Add((Guid)sqlDataReader["ItemId"]);
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1083421u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportFailedItems.Items: {0}.", ex);
				throw;
			}
		}
		Remove(upa, dcId, list2, needRemovedItems: false);
		return list;
	}

	internal static List<Guid> GetCurrentRunItems(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid dcId)
	{
		List<Guid> list = new List<Guid>();
		List<Guid> list2 = new List<Guid>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = upa.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportGetCurrentRunFailedItems");
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				while (sqlDataReader.Read())
				{
					if (sqlDataReader["Expiration"] != null && sqlDataReader["Expiration"] != DBNull.Value)
					{
						DateTime dateTime = (DateTime)sqlDataReader["Expiration"];
						if (dateTime < DateTime.UtcNow)
						{
							list2.Add((Guid)sqlDataReader["ItemId"]);
							continue;
						}
					}
					list.Add((Guid)sqlDataReader["ItemId"]);
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1648855u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportFailedItems.Items: {0}.", ex);
				throw;
			}
		}
		Remove(upa, dcId, list2, needRemovedItems: false);
		return list;
	}
}
