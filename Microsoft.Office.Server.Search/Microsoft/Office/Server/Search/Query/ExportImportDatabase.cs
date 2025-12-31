using System;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query.Pipeline;

namespace Microsoft.Office.Server.Search.Query;

internal class ExportImportDatabase
{
	private SearchServiceApplication _searchApp;

	private SqlSession MySqlSession => new SqlSession(_searchApp.SearchSettingsDatabaseConnectionString);

	public ExportImportDatabase(SearchServiceApplication searchApp)
	{
		_searchApp = searchApp;
	}

	public Microsoft.Office.Server.Search.Query.ImportMap GetImportMapForOwner(SearchObjectOwner owner, int includeLevels)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(_searchApp, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetImportMapListForOwner");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = ((owner.SPFarmId == Guid.Empty) ? SqlGuid.Null : ((SqlGuid)owner.SPFarmId));
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = ((owner.SPSiteSubscriptionId == Guid.Empty) ? SqlGuid.Null : ((SqlGuid)owner.SPSiteSubscriptionId));
			sqlCommand.Parameters.Add("@SiteCollectionId", SqlDbType.UniqueIdentifier).Value = ((owner.SPSiteId == Guid.Empty) ? SqlGuid.Null : ((SqlGuid)owner.SPSiteId));
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = ((owner.SPWebId == Guid.Empty) ? SqlGuid.Null : ((SqlGuid)owner.SPWebId));
			sqlCommand.Parameters.Add("@IncludeLevels", SqlDbType.TinyInt).Value = includeLevels;
			using SqlDataReader sqlDataReader = MySqlSession.ExecuteReader(sqlCommand);
			Microsoft.Office.Server.Search.Query.ImportMap importMap = new Microsoft.Office.Server.Search.Query.ImportMap();
			while (sqlDataReader.Read())
			{
				Microsoft.Office.Server.Search.Query.ImportMapRecord importMapRecord = null;
				try
				{
					importMapRecord = new Microsoft.Office.Server.Search.Query.ImportMapRecord(sqlDataReader);
					importMap.Add(importMapRecord);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1974672u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, $"PackageManagerDatabase:GetPackageMapForOwner - Error : {ex.ToString()}");
				}
			}
			sqlDataReader.NextResult();
			return importMap;
		}
		catch (SqlException ex2)
		{
			throw Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.TranslateSqlException(ex2);
		}
	}

	public void SaveImportMapForOwner(SearchObjectOwner owner, Microsoft.Office.Server.Search.Query.ImportMap map)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(_searchApp, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SaveImportMapList");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = ((owner.SPFarmId == Guid.Empty) ? SqlGuid.Null : ((SqlGuid)owner.SPFarmId));
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = ((owner.SPSiteSubscriptionId == Guid.Empty) ? SqlGuid.Null : ((SqlGuid)owner.SPSiteSubscriptionId));
			sqlCommand.Parameters.Add("@SiteCollectionId", SqlDbType.UniqueIdentifier).Value = ((owner.SPSiteId == Guid.Empty) ? SqlGuid.Null : ((SqlGuid)owner.SPSiteId));
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = ((owner.SPWebId == Guid.Empty) ? SqlGuid.Null : ((SqlGuid)owner.SPWebId));
			DataTable value = CreateImportMapTable(map);
			SqlParameter sqlParameter = sqlCommand.Parameters.AddWithValue("@ImportMap", value);
			sqlParameter.SqlDbType = SqlDbType.Structured;
			MySqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			throw Microsoft.Office.Server.Search.Query.Pipeline.QueryPipelineErrorHandler.TranslateSqlException(ex);
		}
	}

	private DataTable CreateImportMapTable(Microsoft.Office.Server.Search.Query.ImportMap map)
	{
		DataTable dataTable = new DataTable();
		dataTable.Columns.Add("OriginalId", Type.GetType("System.Guid"));
		dataTable.Columns.Add("ImportedId", Type.GetType("System.Guid"));
		dataTable.Columns.Add("RecordType", Type.GetType("System.String"));
		foreach (Microsoft.Office.Server.Search.Query.ImportMapRecord record in map.Records)
		{
			if (record.StoreInSql)
			{
				DataRow dataRow = dataTable.NewRow();
				dataRow["OriginalId"] = record.OriginalId;
				dataRow["ImportedId"] = record.ImportedId;
				dataRow["RecordType"] = Microsoft.Office.Server.Search.Query.ImportMapRecord.RecTypeToString(record.Type);
				dataTable.Rows.Add(dataRow);
			}
		}
		return dataTable;
	}
}
