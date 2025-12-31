using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data.Sql;
using Microsoft.Office.Server.Upgrade;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.PowerShell;

namespace Microsoft.Office.Server.UserProfiles.PowerShell;

internal class ProfileTransferDatabase
{
	private const string TransferDBSchema = "upa";

	private const string DatabaseNameFormat = "Profile_Transfer_{0}";

	private const string DefaultConnectionString = "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000";

	private const string CreateDatabaseQuery = "CREATE DATABASE {0} ON PRIMARY (NAME='{1}', FILENAME = '{2}') LOG ON (NAME = '{3}', FILENAME = '{4}')";

	private const string AlterDatabaseQuery = "ALTER DATABASE {0} SET SINGLE_USER WITH ROLLBACK IMMEDIATE";

	private const string DropDatabaseQuery = "DROP DATABASE {0}";

	private const string AttachDatabaseQuery = "sp_attach_db @DBName, @fileName";

	private const string DetachDatabaseQuery = "sp_detach_DB @DBName";

	private const string TenantExistsQuery = "SELECT PartitionID FROM [{0}].[Tenants] WHERE PartitionID = @partitionid";

	private const string VersionCheckQuery = "SELECT TOP 1 Version FROM [{0}].Versions WHERE VersionID = @versionId OR VersionID = @extensionVersionID ORDER BY TimeStamp DESC";

	private const string AddOwnerQuery = "sp_addrolemember 'db_owner', @Owner";

	private const string SetTenantsStateToHiddeneQuery = "UPDATE [{0}].Tenants SET State = 3";

	private const string CreateSchemaQuery = "CREATE SCHEMA [{0}]";

	private Guid[] m_partitionIDs;

	private string m_databaseName;

	private SPDatabase m_database;

	private string m_server;

	private int m_batchSize;

	private SqlSchema m_schema;

	private string TargetDBSchema
	{
		get
		{
			if (m_database is SPContentDatabase)
			{
				return "upa";
			}
			Microsoft.Office.Server.Administration.ProfileDatabase profileDatabase = m_database as Microsoft.Office.Server.Administration.ProfileDatabase;
			if (profileDatabase != null && profileDatabase.UpaSchemaEnabled)
			{
				return "upa";
			}
			return "dbo";
		}
	}

	private ProfileTransferDatabase(Guid[] partitionIDs, SPDatabase database, int batchSize, SPServer server)
	{
		if (server != null)
		{
			m_server = server.Name;
		}
		else
		{
			if (database.IsSqlAzure)
			{
				throw new ArgumentException("Cannot migrate profile data on a SQL Azure instance");
			}
			m_server = database.Server.Name;
		}
		m_database = database;
		m_partitionIDs = partitionIDs;
		m_databaseName = string.Format(CultureInfo.InvariantCulture, "Profile_Transfer_{0}", new object[1] { m_partitionIDs[0].ToString("N") });
		m_batchSize = batchSize;
		GetSQLSchema();
	}

	private void GetSQLSchema()
	{
		string databaseConnectionString = m_database.DatabaseConnectionString;
		using SqlConnection sqlConnection = new SqlConnection(databaseConnectionString);
		sqlConnection.Open();
		m_schema = PartitionedDataSqlSchema.BuildPartitionedSchema(sqlConnection, TargetDBSchema, "upa");
	}

	internal static Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase CreateDatabase(string fileName, Guid[] partitionIDs, SPDatabase database, int batchSize, SPServer server, string dbOwner)
	{
		Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase profileTransferDatabase = new Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase(partitionIDs, database, batchSize, server);
		profileTransferDatabase.CreateDB(fileName);
		if (!string.IsNullOrEmpty(dbOwner))
		{
			profileTransferDatabase.AddOwner(dbOwner);
		}
		return profileTransferDatabase;
	}

	internal static Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase AttachDatabase(string fileName, Guid[] partitionIDs, SPDatabase database, int batchSize, SPServer server)
	{
		Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase profileTransferDatabase = new Microsoft.Office.Server.UserProfiles.PowerShell.ProfileTransferDatabase(partitionIDs, database, batchSize, server);
		profileTransferDatabase.AttachDB(fileName);
		return profileTransferDatabase;
	}

	private void CreateDB(string filePath)
	{
		string connectionString = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, "master" });
		string databaseName = m_databaseName;
		string text = m_databaseName + "_log";
		string text2 = (filePath.Contains(".mdf") ? filePath.Replace(".mdf", ".ldf") : (filePath + ".ldf"));
		string cmdText = string.Format(CultureInfo.InvariantCulture, "CREATE DATABASE {0} ON PRIMARY (NAME='{1}', FILENAME = '{2}') LOG ON (NAME = '{3}', FILENAME = '{4}')", m_databaseName, databaseName, filePath, text, text2);
		using (SqlConnection sqlConnection = new SqlConnection(connectionString))
		{
			sqlConnection.Open();
			using SqlCommand sqlCommand = new SqlCommand(cmdText, sqlConnection);
			sqlCommand.ExecuteNonQuery();
		}
		StringBuilder stringBuilder = new StringBuilder();
		using (StringWriter stringWriter = new StringWriter(stringBuilder, CultureInfo.InvariantCulture))
		{
			m_schema.GenerateSchemaForClean(stringWriter);
			stringWriter.Flush();
		}
		string[] array = stringBuilder.ToString().Split(new string[1] { "GO" }, StringSplitOptions.RemoveEmptyEntries);
		string connectionString2 = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, m_databaseName });
		using SqlConnection sqlConnection2 = new SqlConnection(connectionString2);
		sqlConnection2.Open();
		string cmdText2 = string.Format(CultureInfo.InvariantCulture, "CREATE SCHEMA [{0}]", new object[1] { "upa" });
		using (SqlCommand sqlCommand2 = new SqlCommand(cmdText2, sqlConnection2))
		{
			sqlCommand2.ExecuteNonQuery();
		}
		string[] array2 = array;
		foreach (string cmdText3 in array2)
		{
			using SqlCommand sqlCommand3 = new SqlCommand(cmdText3, sqlConnection2);
			sqlCommand3.ExecuteNonQuery();
		}
		connectionString = m_database.DatabaseConnectionString;
		using SqlConnection sqlConnection3 = new SqlConnection(connectionString);
		sqlConnection3.Open();
		Table table = m_schema.Tables[PartitionedDataSqlSchema.VersionsTableName];
		CopyTable(Guid.Empty, table, sqlConnection3, "dbo", sqlConnection2, "upa", m_batchSize);
	}

	private void AttachDB(string fileName)
	{
		string connectionString = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, "master" });
		using SqlConnection sqlConnection = new SqlConnection(connectionString);
		sqlConnection.Open();
		using SqlCommand sqlCommand = new SqlCommand("sp_attach_db @DBName, @fileName", sqlConnection);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add(new SqlParameter("@DBName", SqlDbType.VarChar, 1024));
		sqlParameter.Value = m_databaseName;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add(new SqlParameter("@fileName", SqlDbType.VarChar, 1024));
		sqlParameter2.Value = fileName;
		sqlCommand.ExecuteNonQuery();
	}

	internal void DetachDB()
	{
		string connectionString = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, "master" });
		using SqlConnection sqlConnection = new SqlConnection(connectionString);
		sqlConnection.Open();
		string cmdText = string.Format(CultureInfo.InvariantCulture, "ALTER DATABASE {0} SET SINGLE_USER WITH ROLLBACK IMMEDIATE", new object[1] { m_databaseName });
		using (SqlCommand sqlCommand = new SqlCommand(cmdText, sqlConnection))
		{
			sqlCommand.ExecuteNonQuery();
		}
		using SqlCommand sqlCommand2 = new SqlCommand("sp_detach_DB @DBName", sqlConnection);
		SqlParameter sqlParameter = sqlCommand2.Parameters.Add(new SqlParameter("@DBName", SqlDbType.VarChar, 1024));
		sqlParameter.Value = m_databaseName;
		sqlCommand2.ExecuteNonQuery();
	}

	internal void DeleteDB()
	{
		string connectionString = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, "master" });
		using SqlConnection sqlConnection = new SqlConnection(connectionString);
		sqlConnection.Open();
		string cmdText = string.Format(CultureInfo.InvariantCulture, "ALTER DATABASE {0} SET SINGLE_USER WITH ROLLBACK IMMEDIATE", new object[1] { m_databaseName });
		using (SqlCommand sqlCommand = new SqlCommand(cmdText, sqlConnection))
		{
			sqlCommand.ExecuteNonQuery();
		}
		string cmdText2 = string.Format(CultureInfo.InvariantCulture, "DROP DATABASE {0}", new object[1] { m_databaseName });
		using SqlCommand sqlCommand2 = new SqlCommand(cmdText2, sqlConnection);
		sqlCommand2.ExecuteNonQuery();
	}

	private void AddOwner(string dbOwner)
	{
		string connectionString = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, m_databaseName });
		using SqlConnection sqlConnection = new SqlConnection(connectionString);
		sqlConnection.Open();
		string cmdText = string.Format(CultureInfo.InvariantCulture, "sp_addrolemember 'db_owner', @Owner", new object[1] { "upa" });
		using SqlCommand sqlCommand = new SqlCommand(cmdText, sqlConnection);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add(new SqlParameter("@Owner", SqlDbType.VarChar, 1024));
		sqlParameter.Value = dbOwner;
		sqlCommand.ExecuteNonQuery();
	}

	private void UpdateTenantsToHiddenState()
	{
		string connectionString = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, m_databaseName });
		using SqlConnection sqlConnection = new SqlConnection(connectionString);
		sqlConnection.Open();
		string cmdText = string.Format(CultureInfo.InvariantCulture, "UPDATE [{0}].Tenants SET State = 3", new object[1] { "upa" });
		using SqlCommand sqlCommand = new SqlCommand(cmdText, sqlConnection);
		sqlCommand.ExecuteNonQuery();
	}

	internal void CheckVersionsMatch()
	{
		string connectionString = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, m_databaseName });
		string dBVersion = GetDBVersion(connectionString, "upa");
		string dBVersion2 = GetDBVersion(m_database.DatabaseConnectionString, "dbo");
		if (!string.Equals(dBVersion, dBVersion2))
		{
			throw new InvalidOperationException("The database being imported has a different schema version than the target database.");
		}
	}

	private string GetDBVersion(string connectionString, string schema)
	{
		Guid guid = new Guid((Attribute.GetCustomAttribute(typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseSequence), typeof(GuidAttribute), inherit: true) as GuidAttribute).Value);
		Guid guid2 = new Guid((Attribute.GetCustomAttribute(typeof(Microsoft.Office.Server.Upgrade.ProfileDatabaseExtensionSequence), typeof(GuidAttribute), inherit: true) as GuidAttribute).Value);
		using SqlConnection sqlConnection = new SqlConnection(connectionString);
		sqlConnection.Open();
		string cmdText = string.Format(CultureInfo.InvariantCulture, "SELECT TOP 1 Version FROM [{0}].Versions WHERE VersionID = @versionId OR VersionID = @extensionVersionID ORDER BY TimeStamp DESC", new object[1] { schema });
		using SqlCommand sqlCommand = new SqlCommand(cmdText, sqlConnection);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add(new SqlParameter("@VersionID", SqlDbType.UniqueIdentifier));
		sqlParameter.Value = guid;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add(new SqlParameter("@extensionVersionID", SqlDbType.UniqueIdentifier));
		sqlParameter2.Value = guid2;
		using SqlDataReader sqlDataReader = sqlCommand.ExecuteReader();
		if (!sqlDataReader.Read())
		{
			throw new InvalidOperationException("The database does not have a version in the versions table.");
		}
		return sqlDataReader.GetString(0);
	}

	internal void ExportData(SPCmdlet cmdlet, bool excludeEventLogs, bool setStateToHidden)
	{
		string databaseConnectionString = m_database.DatabaseConnectionString;
		string connectionStringDestination = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, m_databaseName });
		TransferData(cmdlet, databaseConnectionString, TargetDBSchema, connectionStringDestination, "upa", usePartitionID: true, excludeEventLogs);
		if (setStateToHidden)
		{
			cmdlet.WriteVerbose(string.Format(CultureInfo.InvariantCulture, "Updating all Tenants to Hidden state in the transfer database"));
			UpdateTenantsToHiddenState();
		}
	}

	internal void ImportData(SPCmdlet cmdlet, bool excludeEventLogs)
	{
		string connectionStringSource = string.Format(CultureInfo.InvariantCulture, "Data Source={0};Initial Catalog={1};Integrated Security=True;Enlist=False;Pooling=True;Min Pool Size=0;Max Pool Size=100;Connect Timeout=15;Packet Size=8000", new object[2] { m_server, m_databaseName });
		string databaseConnectionString = m_database.DatabaseConnectionString;
		TransferData(cmdlet, connectionStringSource, "upa", databaseConnectionString, TargetDBSchema, usePartitionID: false, excludeEventLogs);
	}

	private void TransferData(SPCmdlet cmdlet, string connectionStringSource, string sourceSchema, string connectionStringDestination, string destinationSchema, bool usePartitionID, bool excludeEventLogs)
	{
		using SqlConnection sqlConnection = new SqlConnection(connectionStringDestination);
		sqlConnection.Open();
		Guid[] partitionIDs = m_partitionIDs;
		for (int i = 0; i < partitionIDs.Length; i++)
		{
			Guid partitionID = partitionIDs[i];
			if (TenantExists(sqlConnection, destinationSchema, partitionID))
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Site subscription {0} already exists in the target database", new object[1] { partitionID.ToString() }));
			}
		}
		using SqlConnection sqlConnection2 = new SqlConnection(connectionStringSource);
		sqlConnection2.Open();
		Guid[] partitionIDs2 = m_partitionIDs;
		for (int j = 0; j < partitionIDs2.Length; j++)
		{
			Guid partitionID2 = partitionIDs2[j];
			if (!TenantExists(sqlConnection2, sourceSchema, partitionID2))
			{
				throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Site subscription {0} does not exist in the source database", new object[1] { partitionID2.ToString() }));
			}
		}
		foreach (Table value in m_schema.Tables.Values)
		{
			if (value.Name == PartitionedDataSqlSchema.VersionsTableName || (excludeEventLogs && PartitionedDataSqlSchema.EventLogTables.Contains(value.Name)))
			{
				continue;
			}
			cmdlet.WriteVerbose(string.Format(CultureInfo.InvariantCulture, "Copying data for table {0}", new object[1] { value.Name }));
			if (!usePartitionID)
			{
				CopyTable(Guid.Empty, value, sqlConnection2, sourceSchema, sqlConnection, destinationSchema, m_batchSize);
				continue;
			}
			Guid[] partitionIDs3 = m_partitionIDs;
			foreach (Guid partitionID3 in partitionIDs3)
			{
				CopyTable(partitionID3, value, sqlConnection2, sourceSchema, sqlConnection, destinationSchema, m_batchSize);
			}
		}
	}

	private static bool TenantExists(SqlConnection connection, string dbSchema, Guid partitionID)
	{
		bool flag = false;
		string cmdText = string.Format(CultureInfo.InvariantCulture, "SELECT PartitionID FROM [{0}].[Tenants] WHERE PartitionID = @partitionid", new object[1] { dbSchema });
		using SqlCommand sqlCommand = new SqlCommand(cmdText, connection);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add(new SqlParameter("@PartitionID", SqlDbType.UniqueIdentifier));
		sqlParameter.Value = partitionID;
		using SqlDataReader sqlDataReader = sqlCommand.ExecuteReader();
		return sqlDataReader.Read();
	}

	private static void CopyTable(Guid partitionID, Table table, SqlConnection sourceConnection, string sourceSchema, SqlConnection destinationConnection, string destinationSchema, int batchSize)
	{
		List<string> list = new List<string>();
		foreach (Column physicalColumn in table.GetPhysicalColumns())
		{
			if (physicalColumn.BaseType != SqlDbType.Timestamp)
			{
				list.Add(physicalColumn.Name);
			}
		}
		string text = string.Join(", ", list.ToArray());
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendLine(string.Format(CultureInfo.InvariantCulture, "SELECT {0} FROM [{1}].[{2}]", new object[3] { text, sourceSchema, table.Name }));
		if (partitionID != Guid.Empty)
		{
			stringBuilder.AppendLine("WHERE PartitionID = @PartitionID");
		}
		string tableName = string.Format(CultureInfo.InvariantCulture, "[{0}].[{1}]", new object[2] { destinationSchema, table.Name });
		using SqlCommand sqlCommand = new SqlCommand(stringBuilder.ToString(), sourceConnection);
		if (partitionID != Guid.Empty)
		{
			SqlParameter sqlParameter = sqlCommand.Parameters.Add(new SqlParameter("@PartitionID", SqlDbType.UniqueIdentifier));
			sqlParameter.Value = partitionID;
		}
		using SqlDataReader reader = sqlCommand.ExecuteReader();
		performBulkCopy(reader, tableName, destinationConnection, batchSize, list);
	}

	private static void performBulkCopy(SqlDataReader reader, string tableName, SqlConnection connection, int batchSize, List<string> columns)
	{
		using SqlBulkCopy sqlBulkCopy = new SqlBulkCopy(connection, SqlBulkCopyOptions.KeepIdentity | SqlBulkCopyOptions.UseInternalTransaction, null);
		foreach (string column in columns)
		{
			sqlBulkCopy.ColumnMappings.Add(column, column);
		}
		sqlBulkCopy.BulkCopyTimeout = 300;
		sqlBulkCopy.BatchSize = batchSize;
		sqlBulkCopy.DestinationTableName = tableName;
		sqlBulkCopy.WriteToServer((IDataReader)reader);
	}
}
