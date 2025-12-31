using System;

namespace Microsoft.SharePoint.Search.Query;

[Flags]
public enum QueryHint
{
	/// <summary />
	None = 0,
	/// <summary />
	OptimizeWithFullTextIndex = 1,
	/// <summary />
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
