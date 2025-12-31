using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration;

internal class SearchServiceApplicationMapProvider : ISPScaleOutDatabaseMapProvider
{
	private SearchServiceApplication _ssa;

	public Guid Id => _ssa.Id;

	internal SearchServiceApplicationMapProvider(SearchServiceApplication ssa)
	{
		_ssa = ssa;
	}

	public IList<SPScaleOutDatabaseMapEntry> GetScaleOutDatabaseMap()
	{
		return _ssa.GetServiceApplicationScaleOutDatabaseMap();
	}
}
