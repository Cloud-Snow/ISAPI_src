using System;
using System.Collections.Generic;
using System.Data.Common;

namespace Microsoft.SharePoint.Administration;

internal interface ISPDatabaseCopyDBHelper
{
	string ConnectionString { get; }

	IEnumerable<Tuple<string, string, int>> GetTables();

	IEnumerable<Tuple<int, string>> GetColumns();

	void DisableIndexes();

	void EnableIndex(string schemaName, string tableName);

	void CleanTables(IEnumerable<string> tableNames);

	DbDataReader ReadTable(IEnumerable<string> columns, string tableName);

	void WriteTable(string sourceTableName, DbDataReader sourceTableReader, IEnumerable<string> columnNames, string targetConnectionString);
}
