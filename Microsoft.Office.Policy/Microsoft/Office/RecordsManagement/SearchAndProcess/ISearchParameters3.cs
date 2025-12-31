using System.Collections.Generic;

namespace Microsoft.Office.RecordsManagement.SearchAndProcess;

public interface ISearchParameters3 : ISearchParameters2, ISearchParameters
{
	bool EnableQueryRules { get; set; }

	bool EnableResultTableStacking { get; set; }

	int? LCID { get; set; }

	HashSet<string> SearchProperties { get; set; }

	int PageSize { get; set; }
}
