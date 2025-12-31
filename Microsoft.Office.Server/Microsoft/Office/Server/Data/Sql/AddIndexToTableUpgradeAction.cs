using System;
using System.IO;

namespace Microsoft.Office.Server.Data.Sql;

internal class AddIndexToTableUpgradeAction : ISchemaUpgradeAction
{
	private string TableName { get; set; }

	private string Name { get; set; }

	private IndexType Type { get; set; }

	private FillFactor Ffactor { get; set; }

	private string[] Columns { get; set; }

	private bool[] SortAscs { get; set; }

	private string[] IncludeCols { get; set; }

	private string WhereClause { get; set; }

	private string SchemaName { get; set; }

	public AddIndexToTableUpgradeAction(string tableName, string indexname, IndexType type, FillFactor ffactor, string[] columns, bool[] sortAsc, string[] includeCols, string whereClause)
	{
		TableName = tableName;
		Name = indexname;
		Type = type;
		Ffactor = ffactor;
		Columns = columns;
		SortAscs = sortAsc;
		IncludeCols = includeCols;
		WhereClause = whereClause;
	}

	private void GenerateUpgradeScript(SqlSchema schema, TextWriter tw)
	{
		Table table = schema.Tables[TableName];
		if (Index.IsIndexTypePK(Type) || Index.IsIndexTypeClustered(Type) || string.IsNullOrEmpty(WhereClause))
		{
			throw new ArgumentException("Cannot add new PK, clustered, unique, or non-filtered index " + Name);
		}
		string text = string.Empty;
		for (int i = 0; i < Columns.Length; i = checked(i + 1))
		{
			if (text.Length != 0)
			{
				text += ", ";
			}
			text = text + "[" + Columns[i] + "]";
			if (SortAscs != null && SortAscs[i])
			{
				text += " DESC";
			}
		}
		tw.WriteLine("\r\nIF NOT EXISTS (SELECT TOP 1 1 FROM sys.indexes WHERE object_id = object_id(N'[{2}].[{0}]') AND name = '{1}') ", table.Name, Name, schema.SchemaName);
		tw.WriteLine("BEGIN");
		tw.WriteLine("\r\nCREATE {2}{3} INDEX [{1}] ON [{7}].[{0}] ({4}) {5} WHERE {6} ", table.Name, Name, "", "NONCLUSTERED", text, (IncludeCols == null) ? "" : ("INCLUDE (" + SqlSchema.ArrayToDelimitedString(IncludeCols, ",") + ")"), WhereClause, schema.SchemaName);
		tw.WriteLine("END");
		tw.WriteLine("GO");
	}

	public void UpdateSchema(SqlSchema schema, TextWriter tw)
	{
		Table table = schema.Tables[TableName];
		Index index = new Index(Name, table, Type, Ffactor, Columns, SortAscs, IncludeCols, WhereClause);
		schema.AddIndex(index);
		if (tw != null)
		{
			GenerateUpgradeScript(schema, tw);
		}
	}
}
