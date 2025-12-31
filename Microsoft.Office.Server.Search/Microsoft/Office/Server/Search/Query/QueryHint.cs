using System;

namespace Microsoft.Office.Server.Search.Query;

/// <summary>Possible values for <see cref="P:Microsoft.Office.Server.Search.Query.Query.Hint" />.</summary>
[Flags]
public enum QueryHint
{
	/// <summary>Allows the query processor to determine whether to use the Microsoft SQL Server database or the search index first.</summary>
	None = 0,
	/// <summary>Instructs the query processor to use the search index first.</summary>
	OptimizeWithFullTextIndex = 1,
	/// <summary>Instructs the query processor to use the Microsoft SQL Server database first.</summary>
	OptimizeWithPropertyStore = 2,
	/// <summary />
	[Obsolete("This hint is provided only for binary backwards compatibility and is no longer applicable.")]
	PropertySelectWithInClause = 0x1000000,
	/// <summary />
	[Obsolete("This hint is provided only for binary backwards compatibility and is no longer applicable.")]
	PropertySelectWithTempTable = 0x2000000,
	UseSqlFirstJoinStrategy = 8,
	AvoidSqlOuterJoins = 0x10
}
