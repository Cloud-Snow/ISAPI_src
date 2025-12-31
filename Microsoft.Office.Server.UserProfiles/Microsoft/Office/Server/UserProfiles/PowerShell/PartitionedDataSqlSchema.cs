using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using Microsoft.Office.Server.Data.Sql;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

public class PartitionedDataSqlSchema : SqlSchema
{
	internal static string VersionsTableName = "Versions";

	private static List<string> ExcludedTables = new List<string> { "AllWebsSynch", "SweepSynch", "ContentDBSynch", "SiteSynch", "UserSites", "GroupWebs", "TenantStateQueue" };

	internal static List<string> EventLogTables = new List<string> { "OrganizationProfileEventLog", "UserProfileEventLog" };

	private PartitionedDataSqlSchema(SqlDbType partitionType, string schemaName, bool foreignKeysEnforced)
		: base(partitionType, schemaName, foreignKeysEnforced)
	{
	}

	public override bool SupportsCopyType(SqlPartitionType copyType, string tableName)
	{
		return false;
	}

	internal override void GenerateSchemaForClean(TextWriter sw)
	{
		base.GenerateSchemaForClean(sw);
		GenerateTables(sw, dropExisting: false, createIfNotExists: true);
	}

	internal static SqlSchema BuildPartitionedSchema(SqlConnection connection, string sourceDBSchema, string dbSchema)
	{
		PartitionedDataSqlSchema partitionedDataSqlSchema = new PartitionedDataSqlSchema(SqlDbType.UniqueIdentifier, dbSchema, foreignKeysEnforced: false);
		foreach (string tableName in GetTableNames(connection, sourceDBSchema))
		{
			Column[] columns = GetTableColumns(tableName, connection, sourceDBSchema).ToArray();
			Table table = new Table(tableName, PartitionOptions.None, LargeValueTypesOffRowOption.Off, null, columns);
			partitionedDataSqlSchema.Tables.Add(table.Name, table);
		}
		Column[] columns2 = GetTableColumns(VersionsTableName, connection, "dbo").ToArray();
		Table table2 = new Table(VersionsTableName, PartitionOptions.None, LargeValueTypesOffRowOption.Off, null, columns2);
		partitionedDataSqlSchema.Tables.Add(table2.Name, table2);
		return partitionedDataSqlSchema;
	}

	private static List<string> GetTableNames(SqlConnection connection, string dbSchema)
	{
		string text = "\r\n                SELECT                     \r\n                    t.name AS TableName\r\n                FROM \r\n                    sys.schemas s\r\n                    INNER JOIN sys.tables t ON t.schema_id = s.schema_id\r\n                    INNER JOIN sys.columns c ON t.OBJECT_ID = c.OBJECT_ID    \r\n                WHERE \r\n                s.name = @schema and\r\n                c.name = 'PartitionID'\r\n                ORDER BY -- Order the tables that have Foreign Key dependencies first\r\n                CASE WHEN t.name = 'Tenants' THEN '01'\r\n                     WHEN t.name = 'DataTypeList' THEN '02'\r\n                     WHEN t.name = 'PropertyList' THEN '03'  -- FK on DataTypeList\r\n                     WHEN t.name = 'DataServiceList' THEN '04'\r\n                     WHEN t.name = 'ProfileSubtypeList' THEN '05'\r\n                     WHEN t.name = 'UserProfile_Full' THEN '06' -- FK on ProfileSubtypeList\r\n                     WHEN t.name = 'OrganizationProfile' THEN '07' -- FK on ProfileSubtypeList\r\n                     WHEN t.name = 'Orgle_List' THEN '08'\r\n                     WHEN t.name = 'Orgle_OpList' THEN '09'\r\n                     WHEN t.name = 'Orgle_Component' THEN '10' -- FK on Orgle_List, Orgle_OpList\r\n                     WHEN t.name = 'Orgle_ErrorMsg' THEN '11'\r\n                     WHEN t.name = 'ActivityApplication' THEN '12'\r\n                     WHEN t.name = 'ActivityType' THEN '13' -- FK on ActivityApplication\r\n                     ELSE t.name END";
		List<string> list = new List<string>();
		using SqlCommand sqlCommand = new SqlCommand(text.ToString(), connection);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add(new SqlParameter("@schema", SqlDbType.VarChar, 1024));
		sqlParameter.Value = dbSchema;
		using SqlDataReader sqlDataReader = sqlCommand.ExecuteReader();
		while (sqlDataReader.Read())
		{
			string item = sqlDataReader.GetString(0);
			if (!ExcludedTables.Contains(item))
			{
				list.Add(item);
			}
		}
		return list;
	}

	private static List<Column> GetTableColumns(string tableName, SqlConnection connection, string dbSchema)
	{
		string text = "\r\n                SELECT COLUMN_NAME, DATA_TYPE, IS_NULLABLE, CHARACTER_MAXIMUM_LENGTH\r\n                FROM INFORMATION_SCHEMA.COLUMNS\r\n                WHERE TABLE_NAME = @tableName\r\n                AND TABLE_SCHEMA = @schema\r\n                AND COLUMNPROPERTY(OBJECT_ID(TABLE_SCHEMA + '.' + TABLE_NAME), COLUMN_NAME, 'IsComputed') = 0";
		List<Column> list = new List<Column>();
		using SqlCommand sqlCommand = new SqlCommand(text.ToString(), connection);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add(new SqlParameter("@tableName", SqlDbType.VarChar, 1024));
		sqlParameter.Value = tableName;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add(new SqlParameter("@schema", SqlDbType.VarChar, 1024));
		sqlParameter2.Value = dbSchema;
		using SqlDataReader sqlDataReader = sqlCommand.ExecuteReader();
		while (sqlDataReader.Read())
		{
			string name = sqlDataReader.GetString(0);
			string text2 = sqlDataReader.GetString(1).ToUpperInvariant();
			SqlDbType t = text2 switch
			{
				"NTEXT" => SqlDbType.NVarChar, 
				"TEXT" => SqlDbType.VarChar, 
				"IMAGE" => SqlDbType.VarBinary, 
				"SQL_VARIANT" => SqlDbType.Variant, 
				_ => (SqlDbType)Enum.Parse(typeof(SqlDbType), text2, ignoreCase: true), 
			};
			string text3 = sqlDataReader.GetString(2);
			bool nullable = text3 == "YES";
			Column item;
			if (sqlDataReader.IsDBNull(3))
			{
				item = new Column(name, t, nullable);
			}
			else
			{
				int num = sqlDataReader.GetInt32(3);
				if (num > 8000)
				{
					num = -1;
				}
				item = new Column(name, t, num, nullable);
			}
			list.Add(item);
		}
		return list;
	}
}
