using System;
using System.Collections.Generic;
using System.Data;
using System.Data.Common;
using System.Data.SqlClient;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPDatabaseCopy
{
	private class DBHelper : ISPDatabaseCopyDBHelper
	{
		private SqlSession m_sqlSession;

		public string ConnectionString => m_sqlSession.ConnectionString;

		public DBHelper(SqlSession sqlSession)
		{
			m_sqlSession = sqlSession;
		}

		public IEnumerable<Tuple<string, string, int>> GetTables()
		{
			using SqlCommand tableListCommand = new SqlCommand();
			tableListCommand.CommandText = "\r\nwith Dependents([Source], [Dependent], [Depth])\r\nas\r\n(\r\n  select FK.referenced_object_id as [Source],\r\n         FK.parent_object_id as [Dependent],\r\n         0 as [Depth]\r\n  from sys.foreign_keys as FK\r\n  where FK.referenced_object_id  <> FK.parent_object_id \r\n  union all\r\n  select D.[Source] as [Source],\r\n         FK.parent_object_id as [Dependent],\r\n         D.[Depth] + 1 as [Depth]\r\n  from Dependents as D\r\n       inner join sys.foreign_keys as FK on FK.referenced_object_id = D.[Dependent]\r\n  where D.[Source] <> FK.parent_object_id and\r\n        FK.referenced_object_id  <> FK.parent_object_id and\r\n        D.[Depth] < 5\r\n),\r\nDistinctDependents([Source], [Dependent])\r\nas\r\n(\r\n\tselect distinct D.[Source], D.[Dependent]\r\n\tfrom Dependents as D\r\n),\r\nDependentCount([Source], [DependentsCount])\r\nas\r\n(\r\n  select D.[Source] as [Source],\r\n         count(*) as [DependentsCount]\r\n  from DistinctDependents as D\r\n  group by D.[Source]\r\n)\r\nselect S.name as [Schema],\r\n       T.name as [Table],\r\n       T.object_id as [Object],\r\n       coalesce(DC.[DependentsCount], 0) AS [DependentsCount]\r\nfrom sys.schemas as S\r\n     inner join sys.tables as T on T.schema_id = S.schema_id\r\n     left outer join DependentCount as DC on DC.[Source] = T.object_id\r\norder by [DependentsCount], [Schema], [Table]\r\n";
			tableListCommand.CommandType = CommandType.Text;
			tableListCommand.CommandTimeout = 60;
			using SqlDataReader tableListReader = m_sqlSession.ExecuteReader(tableListCommand, CommandBehavior.SequentialAccess);
			while (tableListReader.Read())
			{
				string tableSchema = tableListReader.GetString(0);
				string tableName = tableListReader.GetString(1);
				int tableId = tableListReader.GetInt32(2);
				yield return new Tuple<string, string, int>(tableSchema, tableName, tableId);
			}
		}

		public IEnumerable<Tuple<int, string>> GetColumns()
		{
			using SqlCommand columnListCommand = new SqlCommand();
			columnListCommand.CommandText = "\r\nwith ColumnSetTables ([TableId])\r\nas\r\n(\r\n  select T.object_id as [TableId]\r\n  from sys.tables as T\r\n  where exists (select *\r\n                from sys.columns as C\r\n                where C.object_id = T.object_id and\r\n                      C.is_column_set = 1)\r\n),\r\nNonColumnSetTables ([TableId])\r\nas\r\n(\r\n  select T.object_id as [TableId]\r\n  from sys.tables as T\r\n  except\r\n  select CST.[TableId]\r\n  from ColumnSetTables as CST\r\n)\r\nselect C.object_id as [TableId],\r\n       C.name as [Column]\r\nfrom ColumnSetTables as CST\r\n     inner join sys.columns as C on C.object_id = CST.[TableId]\r\nwhere C.is_sparse = 0 and\r\n      C.is_computed = 0\r\nunion all\r\nselect C.object_id as [TableId],\r\n       C.name as [Column]\r\nfrom NonColumnSetTables as NCST\r\n     inner join sys.columns as C on C.object_id = NCST.[TableId]\r\nwhere C.is_column_set = 0 and\r\n      C.is_computed = 0\r\norder by [TableId], [Column]\r\n";
			columnListCommand.CommandType = CommandType.Text;
			columnListCommand.CommandTimeout = 60;
			using SqlDataReader columnListReader = m_sqlSession.ExecuteReader(columnListCommand, CommandBehavior.SequentialAccess);
			while (columnListReader.Read())
			{
				int tableId = columnListReader.GetInt32(0);
				string columnName = columnListReader.GetString(1);
				yield return new Tuple<int, string>(tableId, columnName);
			}
		}

		public void DisableIndexes()
		{
			using SqlCommand sqlCommand = new SqlCommand();
			sqlCommand.CommandText = "\r\nset nocount on;\r\n\r\ndeclare indexCursor cursor local fast_forward for\r\n  select S.name as [Schema],\r\n         T.name as [Table],\r\n         I.name as [Index],\r\n         I.is_disabled as [IsDisabled]\r\n  from sys.schemas as S\r\n       inner join sys.tables as T on T.schema_id = S.schema_id\r\n       inner join sys.indexes as I on I.object_id = T.object_id\r\n  where I.type not in (0, 1) -- Heaps and clustered indexes.\r\n  order by [Schema], [Table], [Index];\r\n\r\nopen indexCursor;\r\n\r\ndeclare @schema sysname;\r\ndeclare @table sysname;\r\ndeclare @index sysname;\r\ndeclare @isDisabled bit;\r\n\r\nfetch indexCursor\r\n  into @schema,\r\n       @table,\r\n       @index,\r\n       @isDisabled;\r\n\r\nwhile @@fetch_status = 0\r\nbegin\r\n  declare @errorMessage nvarchar(max);\r\n  declare @script nvarchar(max) = N'alter index ' +\r\n                                  quotename(@index) +\r\n                                  N' on ' +\r\n                                  quotename(@schema) +\r\n                                  N'.' +\r\n                                  quotename(@table) +\r\n                                  N' disable';\r\n\r\n  execute(@script);\r\n\r\n  fetch indexCursor\r\n    into @schema,\r\n       @table,\r\n       @index,\r\n       @isDisabled;\r\nend;\r\n\r\nclose indexCursor;\r\ndeallocate indexCursor;\r\n";
			sqlCommand.CommandType = CommandType.Text;
			sqlCommand.CommandTimeout = 300;
			m_sqlSession.ExecuteNonQuery(sqlCommand);
		}

		public void EnableIndex(string schemaName, string tableName)
		{
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				sqlCommand.CommandText = "\r\nset nocount on;\r\n\r\ndeclare @quotedTableName nvarchar(517) = quotename(@schema) +\r\n                                         N'.' +\r\n                                         quotename(@table);\r\n\r\ndeclare indexCursor cursor local fast_forward for\r\n  select I.name as [Index]\r\n  from sys.indexes as I\r\n  where I.object_id = object_id(@quotedTableName) and\r\n        I.type not in (0, 1) -- Heaps and clustered indexes.\r\n  order by [Index];\r\n\r\nopen indexCursor;\r\n\r\ndeclare @index sysname;\r\n\r\nfetch indexCursor\r\n  into @index;\r\n\r\nwhile @@fetch_status = 0\r\nbegin\r\n  declare @script nvarchar(max) = N'alter index ' +\r\n                                  quotename(@index) +\r\n                                  N' on ' +\r\n                                  @quotedTableName +\r\n                                  N' rebuild with (online = on (wait_at_low_priority (max_duration = 0 minutes, abort_after_wait = blockers)), maxdop = 0)';\r\n\r\n  --print @script;\r\n  execute(@script);\r\n\r\n  fetch indexCursor\r\n    into @index;\r\nend;\r\n\r\nclose indexCursor;\r\ndeallocate indexCursor;\r\n";
				sqlCommand.CommandType = CommandType.Text;
				sqlCommand.CommandTimeout = 300;
				sqlCommand.Parameters.AddWithValue("@schema", schemaName);
				sqlCommand.Parameters.AddWithValue("@table", tableName);
				m_sqlSession.ExecuteNonQuery(sqlCommand);
			}
			ULS.SendTraceTag(8180231u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "enabled indexes on table {0}.{1} in the target database", schemaName, tableName);
		}

		public void CleanTables(IEnumerable<string> tableNames)
		{
			foreach (string tableName in tableNames)
			{
				using (new SPMonitoredScope("cleaning table: " + tableName))
				{
					using SqlCommand sqlCommand = new SqlCommand();
					sqlCommand.CommandText = string.Format(CultureInfo.InvariantCulture, "\r\nset nocount on;\r\n\r\nbegin try\r\n  truncate table {0};\r\nend try\r\nbegin catch\r\n  while exists (select * from {0})\r\n  begin\r\n    delete top(10000) from {0} with (tablockx);\r\n  end;\r\nend catch;", new object[1] { tableName });
					sqlCommand.CommandType = CommandType.Text;
					sqlCommand.CommandTimeout = 300;
					m_sqlSession.ExecuteNonQuery(sqlCommand);
				}
			}
		}

		public DbDataReader ReadTable(IEnumerable<string> columns, string tableName)
		{
			string text = string.Join(", ", columns);
			if (!string.IsNullOrEmpty(text))
			{
				SqlCommand sqlCommand = new SqlCommand();
				sqlCommand.CommandText = string.Format(CultureInfo.InvariantCulture, "select {0} from {1}", new object[2] { text, tableName });
				sqlCommand.CommandType = CommandType.Text;
				sqlCommand.CommandTimeout = 0;
				return m_sqlSession.ExecuteReader(sqlCommand);
			}
			string text2 = string.Format(CultureInfo.InvariantCulture, "no columns specified for table {0}", new object[1] { tableName });
			ULS.SendTraceTag(8180232u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, text2);
			throw new InvalidOperationException(text2);
		}

		public void WriteTable(string sourceTableName, DbDataReader sourceTableReader, IEnumerable<string> columnNames, string targetConnectionString)
		{
			using SqlBulkCopy sqlBulkCopy = new SqlBulkCopy(targetConnectionString, SqlBulkCopyOptions.KeepIdentity | SqlBulkCopyOptions.TableLock | SqlBulkCopyOptions.UseInternalTransaction);
			sqlBulkCopy.BatchSize = 10000;
			sqlBulkCopy.DestinationTableName = sourceTableName;
			sqlBulkCopy.EnableStreaming = true;
			sqlBulkCopy.BulkCopyTimeout = 0;
			sqlBulkCopy.NotifyAfter = 10000;
			sqlBulkCopy.SqlRowsCopied += delegate(object sender, SqlRowsCopiedEventArgs e)
			{
				ULS.SendTraceTag(8180233u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "copied {0} rows of table {1}", e.RowsCopied, sourceTableName);
			};
			foreach (string columnName in columnNames)
			{
				sqlBulkCopy.ColumnMappings.Add(new SqlBulkCopyColumnMapping(columnName, columnName));
			}
			sqlBulkCopy.WriteToServer((IDataReader)sourceTableReader);
		}
	}

	private class SchemaComparisonResult : ISchemaComparisonResult
	{
		public int DatabaseId { get; set; }

		public string SchemaName { get; set; }

		public string TableName { get; set; }

		public string ColumnName { get; set; }

		public SchemaComparisonResult(int databaseId, string schemaName, string tableName, string columnName)
		{
			DatabaseId = databaseId;
			SchemaName = schemaName;
			TableName = tableName;
			ColumnName = columnName;
		}
	}

	internal class ColumnSchema : IEquatable<ColumnSchema>
	{
		public string Name { get; set; }

		public string QuotedName => DatabaseSchema.s_quotedIdentifierBuilder.QuoteIdentifier(Name);

		public bool Equals(ColumnSchema other)
		{
			if (other == null)
			{
				return false;
			}
			if (QuotedName != other.QuotedName)
			{
				return false;
			}
			return true;
		}

		public override int GetHashCode()
		{
			return Name.GetHashCode();
		}

		public override bool Equals(object other)
		{
			return Equals(other as ColumnSchema);
		}
	}

	internal class TableSchema : IEquatable<TableSchema>
	{
		private class ColumnSchemaEqualityComparer : IEqualityComparer<ColumnSchema>
		{
			public bool Equals(ColumnSchema c1, ColumnSchema c2)
			{
				return c1.Equals(c2);
			}

			public int GetHashCode(ColumnSchema c)
			{
				return c.GetHashCode();
			}
		}

		private HashSet<ColumnSchema> m_columns = new HashSet<ColumnSchema>(s_equalityComparer);

		private static ColumnSchemaEqualityComparer s_equalityComparer = new ColumnSchemaEqualityComparer();

		public string SchemaName { get; set; }

		public string TableName { get; set; }

		public ICollection<ColumnSchema> Columns => m_columns;

		public string QuotedName => DatabaseSchema.s_quotedIdentifierBuilder.QuoteIdentifier(SchemaName) + "." + DatabaseSchema.s_quotedIdentifierBuilder.QuoteIdentifier(TableName);

		public bool IgnoreCopy => TableName.Equals("Versions", StringComparison.OrdinalIgnoreCase);

		public bool Copied { get; set; }

		public bool Cleaned { get; set; }

		public bool Equals(TableSchema other)
		{
			if (other == null)
			{
				return false;
			}
			if (QuotedName != other.QuotedName)
			{
				return false;
			}
			return m_columns.SetEquals(other.m_columns);
		}

		public override bool Equals(object other)
		{
			return Equals(other as TableSchema);
		}

		public override int GetHashCode()
		{
			int num = QuotedName.GetHashCode();
			foreach (ColumnSchema item in Columns.OrderBy((ColumnSchema c) => c.Name))
			{
				num ^= item.GetHashCode();
			}
			return num;
		}
	}

	internal class DatabaseSchema : IEquatable<DatabaseSchema>
	{
		private class TableSchemaEqualityComparer : IEqualityComparer<TableSchema>
		{
			public bool Equals(TableSchema t1, TableSchema t2)
			{
				return t1.Equals(t2);
			}

			public int GetHashCode(TableSchema t)
			{
				return t.GetHashCode();
			}
		}

		internal static SqlCommandBuilder s_quotedIdentifierBuilder = new SqlCommandBuilder();

		internal static readonly ParallelOptions s_parallelOptions = new ParallelOptions
		{
			MaxDegreeOfParallelism = Environment.ProcessorCount
		};

		private HashSet<TableSchema> m_tables = new HashSet<TableSchema>(s_equalityComparer);

		private List<TableSchema> m_tablesList = new List<TableSchema>();

		private ISPDatabaseCopyDBHelper m_dbHelper;

		private static TableSchemaEqualityComparer s_equalityComparer = new TableSchemaEqualityComparer();

		public IEnumerable<TableSchema> Tables => m_tablesList;

		public DatabaseSchema(ISPDatabaseCopyDBHelper dbHelper)
		{
			m_dbHelper = dbHelper;
		}

		public void Initialize()
		{
			Dictionary<int, TableSchema> dictionary = new Dictionary<int, TableSchema>();
			IEnumerable<Tuple<string, string, int>> tables = m_dbHelper.GetTables();
			foreach (Tuple<string, string, int> item7 in tables)
			{
				string item = item7.Item1;
				string item2 = item7.Item2;
				int item3 = item7.Item3;
				TableSchema tableSchema = new TableSchema();
				tableSchema.SchemaName = item;
				tableSchema.TableName = item2;
				TableSchema tableSchema2 = tableSchema;
				dictionary.Add(item3, tableSchema2);
				m_tablesList.Add(tableSchema2);
			}
			ULS.SendTraceTag(8180234u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "obtained a list of table names");
			IEnumerable<Tuple<int, string>> columns = m_dbHelper.GetColumns();
			foreach (Tuple<int, string> item8 in columns)
			{
				int item4 = item8.Item1;
				string item5 = item8.Item2;
				if (dictionary.TryGetValue(item4, out var value))
				{
					ColumnSchema columnSchema = new ColumnSchema();
					columnSchema.Name = item5;
					ColumnSchema item6 = columnSchema;
					value.Columns.Add(item6);
					continue;
				}
				throw new InvalidOperationException("Column with unknown table object ID.");
			}
			ULS.SendTraceTag(8180235u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "obtained a list of column names");
			foreach (TableSchema tables2 in m_tablesList)
			{
				m_tables.Add(tables2);
			}
		}

		public void DisableIndexes()
		{
			m_dbHelper.DisableIndexes();
		}

		public void EnableIndexes()
		{
			Parallel.ForEach(Tables, s_parallelOptions, delegate(TableSchema table)
			{
				m_dbHelper.EnableIndex(table.SchemaName, table.TableName);
			});
		}

		public void CleanTables()
		{
			IEnumerable<TableSchema> enumerable = Tables.Where((TableSchema table) => !table.IgnoreCopy);
			m_dbHelper.CleanTables(enumerable.Select((TableSchema table) => table.QuotedName));
			foreach (TableSchema item in enumerable)
			{
				item.Cleaned = true;
			}
		}

		public void Copy(DatabaseSchema targetDatabase)
		{
			Parallel.ForEach(Tables, s_parallelOptions, delegate(TableSchema table)
			{
				if (!table.IgnoreCopy && table.Columns.Any())
				{
					IEnumerable<string> enumerable = table.Columns.Select((ColumnSchema column) => column.QuotedName);
					using (DbDataReader dbDataReader = m_dbHelper.ReadTable(enumerable, table.QuotedName))
					{
						if (dbDataReader.HasRows)
						{
							m_dbHelper.WriteTable(table.QuotedName, dbDataReader, enumerable, targetDatabase.m_dbHelper.ConnectionString);
							ULS.SendTraceTag(8180236u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "completed copy data of table {0}", table.QuotedName);
						}
					}
					table.Copied = true;
				}
			});
		}

		public bool Equals(DatabaseSchema other)
		{
			if (other == null)
			{
				return false;
			}
			return m_tables.SetEquals(other.m_tables);
		}

		public override int GetHashCode()
		{
			return (from t in Tables
				orderby t.QuotedName
				select t.GetHashCode()).Aggregate((int h1, int h2) => h1 ^ h2);
		}

		public override bool Equals(object other)
		{
			return Equals(other as DatabaseSchema);
		}
	}

	private DatabaseSchema m_sourceDatabase;

	private DatabaseSchema m_targetDatabase;

	internal static ISPDatabaseCopyDBHelper CreateCopyDBHelper(SqlSession session)
	{
		return new DBHelper(session);
	}

	public SPDatabaseCopy(ISPDatabaseCopyDBHelper sourceDBHelper, ISPDatabaseCopyDBHelper targetDBHelper)
	{
		if (sourceDBHelper == null)
		{
			throw new ArgumentNullException("sourceDBHelper");
		}
		m_sourceDatabase = new DatabaseSchema(sourceDBHelper);
		if (targetDBHelper == null)
		{
			throw new ArgumentNullException("targetDBHelper");
		}
		m_targetDatabase = new DatabaseSchema(targetDBHelper);
	}

	private void Initialize()
	{
		m_sourceDatabase.Initialize();
		ULS.SendTraceTag(8180237u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "initialized source database");
		m_targetDatabase.Initialize();
		ULS.SendTraceTag(8180238u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "initialized target database");
	}

	private void Copy()
	{
		bool flag;
		using (new SPMonitoredScope("check compatibility of source and target database"))
		{
			flag = m_targetDatabase.Equals(m_sourceDatabase);
		}
		if (!flag)
		{
			IEnumerable<ISchemaComparisonResult> enumerable = CompareSchema();
			foreach (ISchemaComparisonResult item in enumerable)
			{
				if (string.IsNullOrEmpty(item.ColumnName))
				{
					ULS.SendTraceTag(8943304u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "extra table {0}.{1} in database {2}", item.SchemaName, item.TableName, item.DatabaseId);
				}
				else
				{
					ULS.SendTraceTag(8943305u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "extra column {0} in table {1}.{2} in database {3}", item.ColumnName, item.SchemaName, item.TableName, item.DatabaseId);
				}
			}
			string text = "source and target databases are not schema compatible at the database level";
			ULS.SendTraceTag(8180239u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, text);
			throw new InvalidOperationException(text);
		}
		using (new SPMonitoredScope("disable indexes in the target database"))
		{
			m_targetDatabase.DisableIndexes();
		}
		ULS.SendTraceTag(8180240u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "disabled indexes in the target database");
		using (new SPMonitoredScope("clean all tables in the target database"))
		{
			m_targetDatabase.CleanTables();
		}
		ULS.SendTraceTag(8180241u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "cleaned all tables in the target database");
		ULS.SendTraceTag(8180242u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "starting to copy data from source to target");
		using (new SPMonitoredScope("copy data from source to target database"))
		{
			m_sourceDatabase.Copy(m_targetDatabase);
		}
		ULS.SendTraceTag(8180243u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "completed copy data from source to target successfully");
	}

	private void PostCopy()
	{
		ULS.SendTraceTag(8180244u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "enabling indexes on all tables in the target database");
		using (new SPMonitoredScope("enable indexes in the target database"))
		{
			m_targetDatabase.EnableIndexes();
		}
		ULS.SendTraceTag(8180245u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Verbose, "enabled indexes on all tables in the target database");
	}

	public void CopyDatabase()
	{
		Initialize();
		Copy();
		PostCopy();
	}

	public IEnumerable<ISchemaComparisonResult> CompareSchema()
	{
		List<ISchemaComparisonResult> list = new List<ISchemaComparisonResult>();
		Initialize();
		bool flag;
		using (new SPMonitoredScope("check compatibility of source and target database"))
		{
			flag = m_targetDatabase.Equals(m_sourceDatabase);
		}
		if (flag)
		{
			return list;
		}
		Dictionary<string, TableSchema> dictionary = m_sourceDatabase.Tables.ToDictionary((TableSchema t) => t.QuotedName);
		Dictionary<string, TableSchema> dictionary2 = m_targetDatabase.Tables.ToDictionary((TableSchema t) => t.QuotedName);
		foreach (TableSchema value3 in dictionary.Values)
		{
			if (dictionary2.TryGetValue(value3.QuotedName, out var value))
			{
				foreach (ColumnSchema item5 in value3.Columns.Except(value.Columns))
				{
					ISchemaComparisonResult item = new SchemaComparisonResult(0, value3.SchemaName, value3.TableName, item5.Name);
					list.Add(item);
				}
			}
			else
			{
				ISchemaComparisonResult item2 = new SchemaComparisonResult(0, value3.SchemaName, value3.TableName, null);
				list.Add(item2);
			}
		}
		foreach (TableSchema value4 in dictionary2.Values)
		{
			if (dictionary.TryGetValue(value4.QuotedName, out var value2))
			{
				foreach (ColumnSchema item6 in value4.Columns.Except(value2.Columns))
				{
					ISchemaComparisonResult item3 = new SchemaComparisonResult(1, value4.SchemaName, value4.TableName, item6.Name);
					list.Add(item3);
				}
			}
			else
			{
				ISchemaComparisonResult item4 = new SchemaComparisonResult(1, value4.SchemaName, value4.TableName, null);
				list.Add(item4);
			}
		}
		return list;
	}
}
