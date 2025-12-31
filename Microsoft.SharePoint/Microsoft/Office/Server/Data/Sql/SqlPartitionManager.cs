using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Globalization;
using System.IO;
using System.Text;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Utilities.Sql;

namespace Microsoft.Office.Server.Data.Sql;

internal class SqlPartitionManager
{
	private const string commaDelimiter = ",";

	private IEnumerable<SqlSchema> m_schemas;

	protected SPLog m_log;

	private Dictionary<Table, Dictionary<string, string>> m_tblToColToVal;

	private Dictionary<Table, List<string>> m_tblToIsFormattedColVal;

	private Dictionary<Table, List<string>> m_tblFilterPredicates;

	private Dictionary<SqlSchema, List<Table>> m_schemaToTbl;

	private Dictionary<Table, SqlSchema> m_tblToSchema;

	private Dictionary<string, SqlSchema> m_schemasByName;

	public SqlPartitionManager(IEnumerable<SqlSchema> schemas, SPLog log)
	{
		m_log = log;
		m_schemas = schemas;
		m_tblToColToVal = new Dictionary<Table, Dictionary<string, string>>();
		m_tblToIsFormattedColVal = new Dictionary<Table, List<string>>();
		m_tblFilterPredicates = new Dictionary<Table, List<string>>();
		m_schemaToTbl = new Dictionary<SqlSchema, List<Table>>();
		m_tblToSchema = new Dictionary<Table, SqlSchema>();
		m_schemasByName = new Dictionary<string, SqlSchema>();
		foreach (SqlSchema schema in schemas)
		{
			m_schemaToTbl[schema] = new List<Table>();
			m_schemasByName.Add(schema.UniqueSchemaName, schema);
			foreach (Table value in schema.Tables.Values)
			{
				if (!Table.CanSerializeAndDeserialize(value.BackupSetting))
				{
					continue;
				}
				m_tblFilterPredicates[value] = new List<string>();
				m_tblToColToVal[value] = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
				m_schemaToTbl[schema].Add(value);
				m_tblToSchema[value] = schema;
				foreach (Column physicalColumn in value.GetPhysicalColumns())
				{
					if (!(physicalColumn is IdentityColumn) || (value.BackupSetting & PartitionOptions.PreserveIdentity) != PartitionOptions.None)
					{
						m_tblToColToVal[value][physicalColumn.Name] = physicalColumn.Name;
					}
				}
			}
		}
	}

	internal void ReplaceSourceColumnValue(string schemaName, string tableName, string colName, string newValueForTarget, bool isFormatted)
	{
		foreach (Table item in m_schemaToTbl[m_schemasByName[schemaName]])
		{
			if (item.Name.Equals(tableName, StringComparison.OrdinalIgnoreCase))
			{
				Column srcCol = item.SchemaColumns[colName];
				ReplaceSourceColumnValue(item, srcCol, newValueForTarget, isFormatted);
				break;
			}
		}
	}

	public void ReplaceSourceColumnValue(Table srcTbl, Column srcCol, string newValueForTarget)
	{
		ReplaceSourceColumnValue(srcTbl, srcCol, newValueForTarget, isFormatted: false);
	}

	public void ReplaceSourceColumnValue(Table srcTbl, Column srcCol, string newValueForTarget, bool isFormatted)
	{
		m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Replacing column {0}.{1} = {2}.", new object[3] { srcTbl.Name, srcCol.Name, newValueForTarget }));
		m_tblToColToVal[srcTbl][srcCol.Name] = newValueForTarget;
		if (isFormatted)
		{
			List<string> value = null;
			if (!m_tblToIsFormattedColVal.TryGetValue(srcTbl, out value))
			{
				value = new List<string>();
				m_tblToIsFormattedColVal.Add(srcTbl, value);
			}
			if (!value.Exists((string str) => string.Compare(str, srcCol.Name, StringComparison.OrdinalIgnoreCase) == 0))
			{
				value.Add(srcCol.Name);
			}
		}
	}

	public void AddFilterPredicate(Table srcTbl, string predicate)
	{
		m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Adding filter predicate for {0}. {1}.", new object[2] { srcTbl.Name, predicate }));
		m_tblFilterPredicates[srcTbl].Add(predicate);
	}

	internal void SetupPartitionReplacementRule(Guid newId, SqlPartitionType partitionType)
	{
		foreach (SqlSchema schema in m_schemas)
		{
			foreach (Table value in schema.Tables.Values)
			{
				if (!SPFarm.CheckFlag(ServerDebugFlags.DisableIgnoringSchemaTablesForSiteCopy) && !schema.SupportsCopyType(partitionType, value.Name))
				{
					m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Skipping SetupPartitionReplacementRule for table {0} because this schema does not want this table copied.", new object[1] { value.Name }));
				}
				else if (Table.CanSerializeAndDeserialize(value.BackupSetting))
				{
					if (value.PartitionColumn.BaseType != SqlDbType.UniqueIdentifier)
					{
						string message = SPResource.GetString("PartitionMustBeUniqueIdentifier", SqlDbType.UniqueIdentifier.ToString());
						throw new InvalidOperationException(message);
					}
					ReplaceSourceColumnValue(value, value.PartitionColumn, "'" + newId.ToString() + "'");
				}
			}
			foreach (Microsoft.SharePoint.Utilities.Sql.ForeignKeyConstraint foreignKey in schema.ForeignKeys)
			{
				for (int i = 0; i < foreignKey.RightCols.Count; i++)
				{
					if (foreignKey.RightCols[i] == foreignKey.RightTable.PartitionColumn && Table.CanSerializeAndDeserialize(foreignKey.LeftTable.BackupSetting))
					{
						ReplaceSourceColumnValue(foreignKey.LeftTable, foreignKey.LeftCols[i], "'" + newId.ToString() + "'");
					}
				}
			}
		}
	}

	private Table GetTableByName(string uniqueSchemaName, string tableName)
	{
		if (m_schemasByName.TryGetValue(uniqueSchemaName, out var value) && value.Tables.TryGetValue(tableName, out var value2))
		{
			return value2;
		}
		string text = uniqueSchemaName + "." + tableName;
		throw new SPException(SPResource.GetString("TableNotFoundByName", text));
	}

	public void Copy(SqlSession destSqlSess, SPDatabase srcDatabase, SPDatabase destDatabase, SqlPartitionKey partKey)
	{
		CopyCore(destSqlSess, srcDatabase, destDatabase, partKey, useBatching: false, migrateAcrossSchemas: false, migrateAcrossServerInstances: false);
	}

	public void Migrate(SqlSession destSqlSess, SPDatabase srcDatabase, SPDatabase destDatabase, SqlPartitionKey partKey, bool useDifferentSchemaNames, bool useLinkedSqlServerInstances)
	{
		CopyCore(destSqlSess, srcDatabase, destDatabase, partKey, useBatching: false, useDifferentSchemaNames, useLinkedSqlServerInstances);
	}

	internal void Copy(SqlSession destSqlSess, SPDatabase srcDatabase, SPDatabase destDatabase, SqlPartitionKey partKey, bool useBatching)
	{
		CopyCore(destSqlSess, srcDatabase, destDatabase, partKey, useBatching, migrateAcrossSchemas: false, migrateAcrossServerInstances: false);
	}

	internal void Copy(SqlSession destSqlSess, SPDatabase srcDatabase, SPDatabase destDatabase, SqlPartitionKey partKey, bool useBatching, Func<SqlSchema, Table, bool> copyPreProcessor)
	{
		CopyCore(destSqlSess, srcDatabase, destDatabase, partKey, useBatching, migrateAcrossSchemas: false, migrateAcrossServerInstances: false, copyPreProcessor);
	}

	private void CopyCore(SqlSession destSqlSess, SPDatabase srcDatabase, SPDatabase destDatabase, SqlPartitionKey partKey, bool useBatching, bool migrateAcrossSchemas, bool migrateAcrossServerInstances, Func<SqlSchema, Table, bool> copyPreProcessor = null)
	{
		m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Copying partition with values ({0}) from {1} to {2}.", new object[3] { partKey, srcDatabase.Name, destDatabase.Name }));
		try
		{
			foreach (SqlSchema key in m_schemaToTbl.Keys)
			{
				CopySchema(key, srcDatabase, destDatabase, useBatching, partKey, destSqlSess, migrateAcrossSchemas, migrateAcrossServerInstances, copyPreProcessor);
			}
		}
		catch (Exception ex)
		{
			m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Error copying, caller should rollback transaction. {0}", new object[1] { ex }));
			throw;
		}
	}

	private IEnumerable<Table> SortTables(SqlSchema schema, List<Table> tables)
	{
		List<Microsoft.SharePoint.Utilities.Sql.ForeignKeyConstraint> list = new List<Microsoft.SharePoint.Utilities.Sql.ForeignKeyConstraint>(schema.ForeignKeys);
		List<Tuple<Table, Table>> list2 = new List<Tuple<Table, Table>>();
		foreach (Microsoft.SharePoint.Utilities.Sql.ForeignKeyConstraint item in list)
		{
			list2.Add(new Tuple<Table, Table>(item.LeftTable, item.RightTable));
		}
		TopologicallySortedGraph<Table> topologicallySortedGraph = new TopologicallySortedGraph<Table>(tables, list2, allowSelfReferences: true);
		return topologicallySortedGraph.SortedNodes;
	}

	private IEnumerable<Table> TopologicallySortLeavesFirst(SqlSchema schema, List<Table> tables, ref int numTables)
	{
		numTables = tables.Count;
		if (!schema.AreForeignKeysEnforced)
		{
			return tables;
		}
		List<Table> list = new List<Table>(SortTables(schema, tables));
		list.Reverse();
		return list;
	}

	private void CopySchema(SqlSchema schema, SPDatabase srcDatabase, SPDatabase destDatabase, bool useBatching, SqlPartitionKey partKey, SqlSession destSqlSess, bool migrateAcrossSchemas, bool migrateAcrossServerInstances, Func<SqlSchema, Table, bool> copyPreProcessor = null)
	{
		int num = 0;
		int numTables = 0;
		IEnumerable<Table> enumerable = TopologicallySortLeavesFirst(schema, m_schemaToTbl[schema], ref numTables);
		foreach (Table item in enumerable)
		{
			if (!SPFarm.CheckFlag(ServerDebugFlags.DisableIgnoringSchemaTablesForSiteCopy) && !schema.SupportsCopyType(partKey.PartitionType, item.Name))
			{
				m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Skipping Copying table {0} because this schema does not want this table copied.", new object[1] { item.Name }));
				continue;
			}
			if (copyPreProcessor != null && !copyPreProcessor(schema, item))
			{
				m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Skipping Copying table {0}.", new object[1] { item.Name }));
				continue;
			}
			m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Copying table {0}.", new object[1] { item.Name }));
			bool handleIdent = (item.BackupSetting & PartitionOptions.PreserveIdentity) != 0;
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				IEnumerable<Column> selfReferentialColumnsForTable = schema.GetSelfReferentialColumnsForTable(item);
				List<Column> list = new List<Column>(selfReferentialColumnsForTable);
				string qualifiedSourceTableName = string.Format(CultureInfo.InvariantCulture, "{0}[{1}].[{2}].[{3}]", migrateAcrossServerInstances ? ("[" + srcDatabase.NormalizedDataSource + "].") : string.Empty, srcDatabase.Name, migrateAcrossSchemas ? schema.SourceSchemaName : schema.SchemaName, item.Name);
				string qualifiedDestinationTableName = string.Format(CultureInfo.InvariantCulture, "[{0}].[{2}].[{1}]", new object[3] { destDatabase.Name, item.Name, schema.SchemaName });
				string text = partKey.BindToSqlCommand(sqlCommand);
				string text2 = item.PartitionColumn.Name + "=" + text;
				foreach (string item2 in m_tblFilterPredicates[item])
				{
					text2 = text2 + " AND " + item2;
				}
				string text3 = null;
				if (item.HasCustomCopySql)
				{
					string dstCols = string.Join(",", m_tblToColToVal[item].Keys);
					string srcCols = string.Join(",", m_tblToColToVal[item].Values);
					text3 = schema.GetCopyTableSql(item, qualifiedSourceTableName, qualifiedDestinationTableName, text2, dstCols, srcCols, useBatching);
				}
				if (string.IsNullOrEmpty(text3))
				{
					if (schema.AreForeignKeysEnforced && list.Count > 0)
					{
						IEnumerable<Column> primaryKeyColumns = item.GetPrimaryKeyColumns();
						text3 = GetCopyFkEnforcedSelfReferentialTableCommand(item, list, primaryKeyColumns, qualifiedSourceTableName, qualifiedDestinationTableName, text2, handleIdent);
					}
					else
					{
						text3 = GetCopyTableCommand(item, qualifiedSourceTableName, qualifiedDestinationTableName, text2, handleIdent);
					}
				}
				sqlCommand.CommandType = CommandType.Text;
				sqlCommand.CommandText = text3;
				m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Running copy command:\n{0}", new object[1] { text3 }));
				destSqlSess.ExecuteNonQuery(sqlCommand);
				double num2 = ((numTables > 0) ? ((double)(++num) * 100.0 / (double)numTables) : 100.0);
				m_log.WriteToConsole(string.Format(CultureInfo.InvariantCulture, "{0:F2}% : {1}.{2} --> {3}.{4}", num2, srcDatabase.Name, schema.SourceSchemaName, destDatabase.Name, schema.SchemaName), overwrite: true);
				if (num2 == 100.0)
				{
					m_log.WriteToConsole(Environment.NewLine);
				}
			}
			m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Done copying table {0}.", new object[1] { item.Name }));
		}
	}

	private string GetCopyTableCommand(Table tbl, string qualifiedSourceTableName, string qualifiedDestinationTableName, string sqlWhere, bool handleIdent)
	{
		string text = string.Join(",", m_tblToColToVal[tbl].Keys);
		string text2 = string.Join(",", m_tblToColToVal[tbl].Values);
		return string.Format(CultureInfo.InvariantCulture, "\r\nSET NOCOUNT ON\r\n{5}\r\nINSERT INTO {1}\r\n    ({2}) \r\nSELECT \r\n    {3} \r\nFROM \r\n    {0} \r\nWHERE \r\n    {4}\r\n{6}", qualifiedSourceTableName, qualifiedDestinationTableName, text, text2, sqlWhere, handleIdent ? string.Format(CultureInfo.InvariantCulture, "SET IDENTITY_INSERT {0} ON ", new object[1] { qualifiedDestinationTableName }) : string.Empty, handleIdent ? string.Format(CultureInfo.InvariantCulture, "SET IDENTITY_INSERT {0} OFF ", new object[1] { qualifiedDestinationTableName }) : string.Empty);
	}

	private string GetCopyFkEnforcedSelfReferentialTableCommand(Table tbl, List<Column> selfReferentialCols, IEnumerable<Column> primaryKeyCols, string qualifiedSourceTableName, string qualifiedDestinationTableName, string sqlWhere, bool handleIdent)
	{
		GroupColToValBySelfReferentiality(m_tblToColToVal[tbl], selfReferentialCols, out var selfReferentialColumnSubstitutions, out var nonSelfReferentialColumnSubstitutions);
		string text = string.Join(",", nonSelfReferentialColumnSubstitutions.Keys);
		string text2 = string.Join(",", nonSelfReferentialColumnSubstitutions.Values);
		string text3 = string.Join(",", selfReferentialColumnSubstitutions.Keys);
		string text4 = GenerateNCommaSeparatedNulls(selfReferentialColumnSubstitutions.Count);
		string text5 = GenerateSetExpression(selfReferentialColumnSubstitutions.Keys, tbl, "SourceTable", "DestinationTable");
		string text6 = GenerateEquivalenceExpression(primaryKeyCols, tbl, "SourceTable", "DestinationTable");
		return string.Format(CultureInfo.InvariantCulture, "\r\nSET NOCOUNT ON\r\n{5}\r\nINSERT INTO {1} \r\n    ({2}, {7}) \r\nSELECT \r\n    {3}, {8} \r\nFROM \r\n    {0} as {11}\r\nWHERE \r\n    {4}\r\n{6}\r\n\r\nUPDATE {12}\r\nSET\r\n    {9}\r\nFROM\r\n    {0} as {11},\r\n    {1} as {12}\r\nWHERE\r\n{10}", qualifiedSourceTableName, qualifiedDestinationTableName, text, text2, sqlWhere, handleIdent ? string.Format(CultureInfo.InvariantCulture, "SET IDENTITY_INSERT {0} ON ", new object[1] { qualifiedDestinationTableName }) : string.Empty, handleIdent ? string.Format(CultureInfo.InvariantCulture, "SET IDENTITY_INSERT {0} OFF ", new object[1] { qualifiedDestinationTableName }) : string.Empty, text3, text4, text5, text6, "SourceTable", "DestinationTable");
	}

	private void GroupColToValBySelfReferentiality(Dictionary<string, string> allColumnSubstitutions, IEnumerable<Column> selfReferentialColumns, out Dictionary<string, string> selfReferentialColumnSubstitutions, out Dictionary<string, string> nonSelfReferentialColumnSubstitutions)
	{
		selfReferentialColumnSubstitutions = new Dictionary<string, string>();
		nonSelfReferentialColumnSubstitutions = new Dictionary<string, string>();
		foreach (KeyValuePair<string, string> allColumnSubstitution in allColumnSubstitutions)
		{
			bool flag = false;
			foreach (Column selfReferentialColumn in selfReferentialColumns)
			{
				if (selfReferentialColumn.Name == allColumnSubstitution.Key)
				{
					flag = true;
					break;
				}
			}
			if (flag)
			{
				selfReferentialColumnSubstitutions.Add(allColumnSubstitution.Key, allColumnSubstitution.Value);
			}
			else
			{
				nonSelfReferentialColumnSubstitutions.Add(allColumnSubstitution.Key, allColumnSubstitution.Value);
			}
		}
	}

	private string GenerateSetExpression(IEnumerable<string> colsEnumerable, Table simpleTable, string sourceTableName, string destinationTableName)
	{
		List<string> list = new List<string>(colsEnumerable);
		StringBuilder stringBuilder = new StringBuilder();
		AppendAnySet(stringBuilder, 0, list, simpleTable, sourceTableName, destinationTableName);
		for (int i = 1; i < list.Count; i++)
		{
			stringBuilder.Append(",");
			AppendAnySet(stringBuilder, i, list, simpleTable, sourceTableName, destinationTableName);
		}
		return stringBuilder.ToString();
	}

	private void AppendAnySet(StringBuilder result, int i, List<string> cols, Table simpleTable, string sourceTableName, string destinationTableName)
	{
		if (!(m_tblToColToVal[simpleTable][cols[i]] == cols[i]))
		{
			AppendPartitionKeySet(result, cols[i], destinationTableName, sourceTableName, m_tblToColToVal[simpleTable][cols[i]]);
		}
		else
		{
			AppendEquivalenceExpression(result, cols[i], destinationTableName, sourceTableName);
		}
	}

	private string GenerateEquivalenceExpression(IEnumerable<Column> colsEnumerable, Table simpleTable, string sourceTableName, string destinationTableName)
	{
		List<Column> list = new List<Column>(colsEnumerable);
		StringBuilder stringBuilder = new StringBuilder();
		AppendAnyEquivalence(stringBuilder, 0, list, simpleTable, sourceTableName, destinationTableName);
		for (int i = 1; i < list.Count; i++)
		{
			stringBuilder.Append(" AND ");
			AppendAnyEquivalence(stringBuilder, i, list, simpleTable, sourceTableName, destinationTableName);
		}
		return stringBuilder.ToString();
	}

	private void AppendAnyEquivalence(StringBuilder result, int i, List<Column> cols, Table simpleTable, string sourceTableName, string destinationTableName)
	{
		string text = m_tblToColToVal[simpleTable][cols[i].Name];
		if (!(text == cols[i].Name))
		{
			AppendPartitionKeyEquivalence(result, cols[i].Name, destinationTableName, text);
		}
		else
		{
			AppendEquivalenceExpression(result, cols[i].Name, destinationTableName, sourceTableName);
		}
	}

	private void AppendPartitionKeySet(StringBuilder builder, string col, string destinationTableName, string sourceTableName, string partitionKeyExpression)
	{
		builder.Append(destinationTableName + "." + col);
		builder.Append("=");
		builder.Append(string.Format(CultureInfo.InvariantCulture, "CASE WHEN {0}.{1} IS NULL THEN NULL ELSE {2} END", new object[3] { sourceTableName, col, partitionKeyExpression }));
	}

	private void AppendPartitionKeyEquivalence(StringBuilder builder, string col, string destinationTableName, string partitionKeyExpression)
	{
		builder.Append(destinationTableName + "." + col);
		builder.Append("=");
		builder.Append(partitionKeyExpression);
	}

	private void AppendEquivalenceExpression(StringBuilder builder, string col, string destinationTableName, string sourceTableName)
	{
		builder.Append(destinationTableName + "." + col);
		builder.Append("=");
		builder.Append(sourceTableName + "." + col);
	}

	private string GenerateNCommaSeparatedNulls(int n)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("NULL");
		for (int i = 2; i <= n; i++)
		{
			stringBuilder.Append(",NULL");
		}
		return stringBuilder.ToString();
	}

	private void SerializeExtensionInfo(BinaryWriter bw, SPDatabase database)
	{
		WriteExtensionVersions(bw, database);
		bw.Write("END_OF_EXTENSIONS");
	}

	protected internal virtual void WriteExtensionVersions(BinaryWriter bw, SPDatabase database)
	{
	}

	public void Serialize(SPDatabase database, SqlPartitionKey partKey, BinaryWriter bw)
	{
		SqlSession sqlSess = new SqlSession(database.DatabaseConnectionString, SqlSessionIdentity.Process, 0, bindReqGuid: false, partKey);
		Serialize(database, sqlSess, partKey, bw);
	}

	protected void Serialize(SPDatabase database, SqlSession sqlSess, SqlPartitionKey partKey, BinaryWriter bw)
	{
		if (database != null && !string.IsNullOrEmpty(database.Name))
		{
			m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Serializing partition with values ({0}) from {1}.", new object[2] { partKey, database.Name }));
		}
		partKey.Serialize(bw);
		try
		{
			SerializeExtensionInfo(bw, database);
			foreach (SqlSchema key in m_schemaToTbl.Keys)
			{
				int numTables = 0;
				IEnumerable<Table> enumerable = TopologicallySortLeavesFirst(key, m_schemaToTbl[key], ref numTables);
				foreach (Table item in enumerable)
				{
					string text = string.Join("#", key.UniqueSchemaName, item.Name);
					m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Serializing table {0}.", new object[1] { text }));
					bw.Write(text);
					SerializeTable(bw, item, sqlSess, partKey, key);
				}
			}
			bw.Write("END_OF_BACKUP");
		}
		catch (Exception ex)
		{
			m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Error serializing, caller should delete binary stream file. {0}", new object[1] { ex }));
			throw;
		}
	}

	private void SerializeTable(BinaryWriter bw, Table t, SqlSession sqlSess, SqlPartitionKey partKey, SqlSchema schema)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string[] array = new string[m_tblToColToVal[t].Keys.Count];
		m_tblToColToVal[t].Keys.CopyTo(array, 0);
		string[] array2 = new string[m_tblToColToVal[t].Values.Count];
		m_tblToColToVal[t].Values.CopyTo(array2, 0);
		string text = null;
		if (partKey.IsRange)
		{
			text = t.PartitionColumn.Name + ">=" + partKey.BindRangePointToSqlCommand(sqlCommand, isStart: true);
			text += " AND ";
			text = text + t.PartitionColumn.Name + "<=" + partKey.BindRangePointToSqlCommand(sqlCommand, isStart: false);
		}
		else
		{
			text = t.PartitionColumn.Name + "=" + partKey.BindToSqlCommand(sqlCommand);
		}
		foreach (string item in m_tblFilterPredicates[t])
		{
			text = text + " AND " + item;
		}
		string commandText = string.Format(CultureInfo.InvariantCulture, "\r\nSET NOCOUNT ON\r\nSELECT \r\n    {0} \r\nFROM \r\n    {3}.{1} \r\nWHERE \r\n    {2}", SqlSchema.ArrayToDelimitedString(array2, ","), t.Name, text, schema.SchemaName);
		sqlCommand.CommandType = CommandType.Text;
		sqlCommand.CommandText = commandText;
		using SqlDataReader sqlDataReader = sqlSess.ExecuteReader(sqlCommand, CommandBehavior.SequentialAccess);
		long num = 0L;
		while (sqlDataReader.Read())
		{
			if (num++ > 0 && num % 5000 == 0)
			{
				m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Serialized {0} rows for table {1}.", new object[2] { t.Name, num }));
			}
			for (int i = 0; i < array2.Length; i++)
			{
				Column column = t.LookupPhysicalColumns(array[i]);
				if (!sqlDataReader.IsDBNull(i) || column.HasDefaultExpression)
				{
					bw.Write(column.Name);
					SqlDbType baseType = column.BaseType;
					if (sqlDataReader.IsDBNull(i))
					{
						bw.Write(29);
					}
					else if (baseType == SqlDbType.Variant)
					{
						WriteVariantType(bw, sqlDataReader, baseType, i);
					}
					else
					{
						WriteNonVariantType(bw, sqlDataReader, baseType, i);
					}
				}
			}
			bw.Write("END_OF_ROW");
		}
		bw.Write("END_OF_TABLE");
	}

	private void WriteNonVariantType(BinaryWriter bw, SqlDataReader dr, SqlDbType type, int i)
	{
		bw.Write((int)type);
		switch (type)
		{
		case SqlDbType.Binary:
		case SqlDbType.VarBinary:
		{
			int value2 = (int)dr.GetBytes(i, 0L, null, 0, 0);
			bw.Write(value2);
			long num3 = 0L;
			long num4 = 0L;
			byte[] array2 = new byte[64320];
			do
			{
				num3 = dr.GetBytes(i, num4, array2, 0, array2.Length);
				bw.Write(array2, 0, (int)num3);
				num4 += num3;
			}
			while (num3 > 0);
			break;
		}
		case SqlDbType.Bit:
			bw.Write(dr.GetBoolean(i));
			break;
		case SqlDbType.Char:
		case SqlDbType.NChar:
		case SqlDbType.NVarChar:
		case SqlDbType.VarChar:
		{
			int value = (int)dr.GetChars(i, 0L, null, 0, 0);
			bw.Write(value);
			long num = 0L;
			long num2 = 0L;
			char[] array = new char[32160];
			do
			{
				num = dr.GetChars(i, num2, array, 0, array.Length);
				bw.Write(array, 0, (int)num);
				num2 += num;
			}
			while (num > 0);
			break;
		}
		case SqlDbType.Xml:
			bw.Write(dr.GetString(i));
			break;
		case SqlDbType.DateTime:
		case SqlDbType.Date:
			bw.Write(dr.GetDateTime(i).ToBinary());
			break;
		case SqlDbType.Float:
			bw.Write(dr.GetDouble(i));
			break;
		case SqlDbType.BigInt:
			bw.Write(dr.GetInt64(i));
			break;
		case SqlDbType.Int:
			bw.Write(dr.GetInt32(i));
			break;
		case SqlDbType.SmallInt:
			bw.Write(dr.GetInt16(i));
			break;
		case SqlDbType.TinyInt:
			bw.Write(dr.GetByte(i));
			break;
		case SqlDbType.UniqueIdentifier:
			bw.Write(dr.GetGuid(i).ToByteArray());
			break;
		case SqlDbType.Decimal:
			bw.Write(dr.GetDecimal(i));
			break;
		default:
			throw new InvalidOperationException("Cannot serialize type " + dr.GetFieldType(i));
		}
	}

	private void WriteVariantType(BinaryWriter bw, SqlDataReader dr, SqlDbType type, int i)
	{
		object value = dr.GetValue(i);
		type = SqlSchema.SystemTypeToSqlDbType(value.GetType());
		bw.Write((int)type);
		switch (type)
		{
		case SqlDbType.VarBinary:
		{
			byte[] array = (byte[])value;
			bw.Write(array.Length);
			bw.Write(array);
			break;
		}
		case SqlDbType.Bit:
			bw.Write((bool)value);
			break;
		case SqlDbType.NVarChar:
		{
			string text = (string)value;
			bw.Write(text.Length);
			bw.Write(text.ToCharArray());
			break;
		}
		case SqlDbType.DateTime:
		case SqlDbType.Date:
			bw.Write(((DateTime)value).ToBinary());
			break;
		case SqlDbType.Float:
			bw.Write((double)value);
			break;
		case SqlDbType.BigInt:
			bw.Write((long)value);
			break;
		case SqlDbType.Int:
			bw.Write((int)value);
			break;
		case SqlDbType.SmallInt:
			bw.Write((short)value);
			break;
		case SqlDbType.TinyInt:
			bw.Write((byte)value);
			break;
		case SqlDbType.UniqueIdentifier:
			bw.Write(((Guid)value).ToByteArray());
			break;
		case SqlDbType.Decimal:
		{
			SqlDecimal sqlDecimal = new SqlDecimal((decimal)value);
			bw.Write(sqlDecimal.Precision);
			bw.Write(sqlDecimal.Scale);
			bw.Write(sqlDecimal.Value);
			break;
		}
		default:
			throw new InvalidOperationException("Cannot serialize variant type " + type);
		}
	}

	internal void Deserialize(SqlSession sqlSess, SPDatabase database, SeekableBinaryReader br)
	{
		Deserialize(sqlSess, database, br, null);
	}

	protected void Deserialize(SqlSession sqlSess, SPDatabase database, SeekableBinaryReader br, object context)
	{
		SqlPartitionKey sqlPartitionKey = SqlPartitionKey.Deserialize(br);
		if (database != null)
		{
			m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Deserializing partition with values ({0}) to {1}.", new object[2] { sqlPartitionKey, database.Name }));
		}
		try
		{
			VerifyExtensionVersions(br, database);
			string text = br.ReadString();
			while (!text.Equals("END_OF_BACKUP", StringComparison.Ordinal))
			{
				m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Deserializing table {0}.", new object[1] { text }));
				string[] array = text.Split('#');
				string uniqueSchemaName = array[0];
				string tableName = array[1];
				ReadTable(context, br, sqlSess, uniqueSchemaName, tableName);
				text = br.ReadString();
			}
		}
		catch (Exception ex)
		{
			m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Error serializing, caller should rollback transaction and any intermediate changesco. {0}", new object[1] { ex }));
			throw;
		}
	}

	private void VerifyExtensionVersions(SeekableBinaryReader br, SPDatabase toDatabase)
	{
		string text = br.ReadString();
		Dictionary<Type, Version> dictionary = new Dictionary<Type, Version>();
		while (text != "END_OF_EXTENSIONS")
		{
			string input = br.ReadString();
			Type type = Type.GetType(text);
			Version value = Version.Parse(input);
			dictionary.Add(type, value);
			text = br.ReadString();
		}
		VerifyExtensionVersions(toDatabase, dictionary);
	}

	protected internal virtual void VerifyExtensionVersions(SPDatabase toDatabase, Dictionary<Type, Version> extensionVersions)
	{
	}

	private void ReadTable(object context, SeekableBinaryReader br, SqlSession sqlSess, string uniqueSchemaName, string tableName)
	{
		Table tableByName = GetTableByName(uniqueSchemaName, tableName);
		long position = br.Position;
		RunInsert(context, br, sqlSess, tableByName);
		br.Position = position;
		RunFKUpdate(context, br, sqlSess, tableByName);
	}

	private void RunFKUpdate(object context, SeekableBinaryReader br, SqlSession sqlSess, Table t)
	{
		SqlSchema sqlSchema = m_tblToSchema[t];
		IEnumerable<Column> primaryKeyColumns = t.GetPrimaryKeyColumns();
		IEnumerable<Column> enumerable = (sqlSchema.AreForeignKeysEnforced ? sqlSchema.GetSelfReferentialColumnsForTable(t) : new List<Column>());
		string text = br.ReadString();
		while (!text.Equals("END_OF_TABLE", StringComparison.Ordinal))
		{
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				bool flag = false;
				Dictionary<Column, SqlParameter> dictionary = new Dictionary<Column, SqlParameter>();
				Dictionary<Column, SqlParameter> dictionary2 = new Dictionary<Column, SqlParameter>();
				Dictionary<Column, string> dictionary3 = new Dictionary<Column, string>();
				Dictionary<Column, string> dictionary4 = new Dictionary<Column, string>();
				int num = -1;
				while (!text.Equals("END_OF_ROW", StringComparison.Ordinal))
				{
					num++;
					Column column = t.LookupPhysicalColumns(text);
					bool flag2 = false;
					foreach (Column item in enumerable)
					{
						if (text == item.Name)
						{
							flag2 = true;
						}
					}
					SqlParameter columnParameter;
					bool shouldSkipFromColumn;
					string value = ReadColumnForValue(context, br, column, t, num, out columnParameter, out shouldSkipFromColumn);
					if (SqlSchema.ColumnInCollection(column, primaryKeyColumns))
					{
						dictionary.Add(column, columnParameter);
						dictionary3.Add(column, value);
					}
					else if (flag2)
					{
						dictionary2.Add(column, columnParameter);
						dictionary4.Add(column, value);
					}
					flag = flag || shouldSkipFromColumn;
					text = br.ReadString();
				}
				if (!flag && dictionary2.Count > 0)
				{
					string text2 = GenerateFkUpdateSetExpressions(dictionary4);
					string text3 = GenerateFkUpdateEquivalenceExpressions(dictionary3);
					string text4 = string.Format(CultureInfo.InvariantCulture, "\r\nSET NOCOUNT ON\r\nUPDATE [{3}].[{0}]\r\nSET\r\n    {1}\r\nWHERE\r\n    {2}", t.Name, text2, text3, sqlSchema.SchemaName);
					sqlCommand.CommandType = CommandType.Text;
					sqlCommand.CommandText = text4;
					foreach (SqlParameter value2 in dictionary.Values)
					{
						sqlCommand.Parameters.Add(value2);
					}
					foreach (SqlParameter value3 in dictionary2.Values)
					{
						sqlCommand.Parameters.Add(value3);
					}
					m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Running self-referential foreign key update command for import:\n{0}", new object[1] { text4 }));
					sqlSess.ExecuteNonQuery(sqlCommand);
				}
			}
			text = br.ReadString();
		}
	}

	private string GenerateFkUpdateSetExpressions(Dictionary<Column, string> columns)
	{
		List<string> list = new List<string>();
		foreach (KeyValuePair<Column, string> column in columns)
		{
			Column key = column.Key;
			string value = column.Value;
			list.Add(key.Name + "=" + value);
		}
		return string.Join(",", list);
	}

	private string GenerateFkUpdateEquivalenceExpressions(Dictionary<Column, string> columns)
	{
		List<string> list = new List<string>();
		foreach (KeyValuePair<Column, string> column in columns)
		{
			Column key = column.Key;
			string value = column.Value;
			list.Add(key.Name + "=" + value);
		}
		return string.Join(" AND ", list);
	}

	private string ReadColumnForValue(object context, SeekableBinaryReader br, Column c, Table t, int parameterSuffix, out SqlParameter columnParameter, out bool shouldSkipFromColumn)
	{
		string insertValueForType = GetInsertValueForType(br, parameterSuffix, c, out columnParameter, out var colValue);
		insertValueForType = GetSubstitution(c.Name, t, insertValueForType, columnParameter);
		shouldSkipFromColumn = ShouldSkipDeserializationRow(context, c.Name, colValue);
		return insertValueForType;
	}

	private void RunInsert(object context, SeekableBinaryReader br, SqlSession sqlSess, Table t)
	{
		bool flag = (t.BackupSetting & PartitionOptions.PreserveIdentity) != 0;
		SqlSchema sqlSchema = m_tblToSchema[t];
		long num = 0L;
		string text = br.ReadString();
		while (!text.Equals("END_OF_TABLE", StringComparison.Ordinal))
		{
			if (num++ > 0 && num % 5000 == 0)
			{
				m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Deserialized {0} rows for table {1}.", new object[2] { t.Name, num }));
			}
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				bool flag2 = false;
				bool flag3 = false;
				StringBuilder stringBuilder = new StringBuilder();
				StringBuilder stringBuilder2 = new StringBuilder(" VALUES (");
				if (flag)
				{
					stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "\r\nSET NOCOUNT ON\r\nSET IDENTITY_INSERT [{1}].[{0}] ON\r\nINSERT INTO [{1}].[{0}] (", new object[2] { t.Name, sqlSchema.SchemaName }));
				}
				else
				{
					stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "\r\nSET NOCOUNT ON\r\nINSERT INTO [{1}].[{0}] (", new object[2] { t.Name, sqlSchema.SchemaName }));
				}
				while (!text.Equals("END_OF_ROW", StringComparison.Ordinal))
				{
					IEnumerable<Column> selfReferentialCols = (sqlSchema.AreForeignKeysEnforced ? sqlSchema.GetSelfReferentialColumnsForTable(t) : new List<Column>());
					ReadColumn(context, br, text, t, sqlCommand, flag2, stringBuilder, stringBuilder2, selfReferentialCols, out var shouldSkip);
					flag3 = flag3 || shouldSkip;
					text = br.ReadString();
					flag2 = true;
				}
				if (!flag3 && flag2)
				{
					sqlCommand.CommandType = CommandType.Text;
					string text2 = stringBuilder.ToString() + ") " + stringBuilder2.ToString() + ")";
					if (flag)
					{
						text2 += string.Format(CultureInfo.InvariantCulture, "SET IDENTITY_INSERT [{0}].[{1}] OFF", new object[2] { sqlSchema.SchemaName, t.Name });
					}
					sqlCommand.CommandText = text2;
					m_log.Debug(string.Format(CultureInfo.InvariantCulture, "Running import command:\n{0}", new object[1] { text2 }));
					sqlSess.ExecuteNonQuery(sqlCommand);
				}
			}
			text = br.ReadString();
		}
	}

	private void ReadColumn(object context, SeekableBinaryReader br, string colName, Table t, SqlCommand cmd, bool hasCols, StringBuilder sqlInsertCols, StringBuilder sqlInsertVals, IEnumerable<Column> selfReferentialCols, out bool shouldSkip)
	{
		bool flag = false;
		foreach (Column selfReferentialCol in selfReferentialCols)
		{
			if (colName == selfReferentialCol.Name)
			{
				flag = true;
				break;
			}
		}
		Column column = t.LookupPhysicalColumns(colName);
		if (hasCols)
		{
			sqlInsertCols.Append(",");
			sqlInsertVals.Append(",");
		}
		sqlInsertCols.Append(column.Name);
		int count = cmd.Parameters.Count;
		string insertValueForType = GetInsertValueForType(br, count, column, out var sqlParameter, out var colValue);
		if (sqlParameter != null)
		{
			cmd.Parameters.Add(sqlParameter);
		}
		shouldSkip = ShouldSkipDeserializationRow(context, column.Name, colValue);
		if (flag)
		{
			sqlInsertVals.Append("NULL");
			return;
		}
		insertValueForType = GetSubstitution(column.Name, t, insertValueForType, sqlParameter);
		sqlInsertVals.Append(insertValueForType);
	}

	private bool ListContains(List<string> list, string candidate)
	{
		foreach (string item in list)
		{
			if (string.Compare(item, candidate, StringComparison.OrdinalIgnoreCase) == 0)
			{
				return true;
			}
		}
		return false;
	}

	private string GetSubstitution(string columnName, Table tbl, string thisInsertVal, SqlParameter param)
	{
		string text = m_tblToColToVal[tbl][columnName];
		if (!columnName.Equals(text, StringComparison.Ordinal))
		{
			List<string> value = null;
			if (!m_tblToIsFormattedColVal.TryGetValue(tbl, out value) || !ListContains(value, columnName))
			{
				return text;
			}
			string text2 = ((param != null) ? param.ParameterName : "NULL");
			return string.Format(CultureInfo.InvariantCulture, text, new object[1] { text2 });
		}
		return thisInsertVal;
	}

	private string GetInsertValueForType(SeekableBinaryReader br, int parameterSuffix, Column c, out SqlParameter sqlParameter, out object colValue)
	{
		SqlDbType sqlDbType = (SqlDbType)br.ReadInt32();
		switch (sqlDbType)
		{
		case SqlDbType.Udt:
			sqlParameter = null;
			colValue = null;
			return "NULL";
		case SqlDbType.Binary:
		case SqlDbType.VarBinary:
		{
			byte[] array = br.ReadBytes(br.ReadInt32());
			sqlParameter = new SqlParameter("@BYTES" + parameterSuffix, array);
			string parameterName = sqlParameter.ParameterName;
			colValue = array;
			if (array.Length > 8000)
			{
				return "CAST(" + parameterName + " AS VARBINARY(MAX))";
			}
			return "CAST(" + parameterName + " AS VARBINARY(" + ((array.Length == 0) ? 1 : array.Length) + "))";
		}
		case SqlDbType.Bit:
		{
			colValue = br.ReadBoolean();
			sqlParameter = new SqlParameter("@BIT" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS BIT)";
		}
		case SqlDbType.Xml:
		{
			colValue = br.ReadString();
			sqlParameter = new SqlParameter("@XML" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS XML)";
		}
		case SqlDbType.NChar:
		case SqlDbType.NVarChar:
		{
			string text2 = new string(br.ReadChars(br.ReadInt32()));
			sqlParameter = new SqlParameter("@NSTR" + parameterSuffix, text2);
			string parameterName = sqlParameter.ParameterName;
			colValue = text2;
			if (text2.Length > 4000)
			{
				return "CAST(" + parameterName + " AS NVARCHAR(MAX))";
			}
			return "CAST(" + parameterName + " AS NVARCHAR(" + ((text2.Length == 0) ? 1 : text2.Length) + "))";
		}
		case SqlDbType.Char:
		case SqlDbType.VarChar:
		{
			string text = new string(br.ReadChars(br.ReadInt32()));
			sqlParameter = new SqlParameter("@STR" + parameterSuffix, text);
			string parameterName = sqlParameter.ParameterName;
			colValue = text;
			if (text.Length > 8000)
			{
				return "CAST(" + parameterName + " AS VARCHAR(MAX))";
			}
			return "CAST(" + parameterName + " AS VARCHAR(" + ((text.Length == 0) ? 1 : text.Length) + "))";
		}
		case SqlDbType.DateTime:
		{
			colValue = DateTime.FromBinary(br.ReadInt64());
			sqlParameter = new SqlParameter("@DATETIME" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS DATETIME)";
		}
		case SqlDbType.Date:
		{
			colValue = DateTime.FromBinary(br.ReadInt64());
			sqlParameter = new SqlParameter("@DATE" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS DATE)";
		}
		case SqlDbType.Float:
		{
			colValue = br.ReadDouble();
			sqlParameter = new SqlParameter("@FLOAT" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS FLOAT)";
		}
		case SqlDbType.BigInt:
		{
			colValue = br.ReadInt64();
			sqlParameter = new SqlParameter("@BIGINT" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS BIGINT)";
		}
		case SqlDbType.Int:
		{
			colValue = br.ReadInt32();
			sqlParameter = new SqlParameter("@INT" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS INT)";
		}
		case SqlDbType.SmallInt:
		{
			colValue = br.ReadInt16();
			sqlParameter = new SqlParameter("@SMALLINT" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS SMALLINT)";
		}
		case SqlDbType.TinyInt:
		{
			colValue = br.ReadByte();
			sqlParameter = new SqlParameter("@TINYINT" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS TINYINT)";
		}
		case SqlDbType.UniqueIdentifier:
		{
			colValue = new Guid(br.ReadBytes(16));
			sqlParameter = new SqlParameter("@GUID" + parameterSuffix, colValue);
			string parameterName = sqlParameter.ParameterName;
			return "CAST(" + parameterName + " AS UNIQUEIDENTIFIER)";
		}
		case SqlDbType.Decimal:
		{
			byte precision;
			byte scale;
			if (c.BaseType == SqlDbType.Variant)
			{
				precision = br.ReadByte();
				scale = br.ReadByte();
			}
			else
			{
				precision = c.Precision;
				scale = c.Scale;
			}
			colValue = br.ReadDecimal();
			sqlParameter = new SqlParameter("@DECIMAL" + parameterSuffix, colValue);
			sqlParameter.Scale = scale;
			sqlParameter.Precision = precision;
			return "CAST(" + sqlParameter.ParameterName + " AS DECIMAL(" + precision.ToString(CultureInfo.InvariantCulture) + "," + scale.ToString(CultureInfo.InvariantCulture) + "))";
		}
		default:
			throw new InvalidOperationException("Cannot deserialize type" + sqlDbType);
		}
	}

	protected virtual bool ShouldSkipDeserializationRow(object context, string columnName, object columnValue)
	{
		return false;
	}
}
