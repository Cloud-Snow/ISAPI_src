using System;
using System.Collections;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Administration;

[Serializable]
internal class QueryBuilderState
{
	public string QueryTemplate;

	public bool Async;

	public string SourceId;

	public string CollapseSpecification;

	public string RankModelId;

	public string ClientType;

	public List<Microsoft.Office.Server.Search.Administration.ResultSort> Sorts;

	public Hashtable Properties;

	public bool EnableQueryRules;

	public List<Microsoft.Office.Server.Search.Administration.RankRule> RankRules;

	public RefinementCategory[] Filters;

	public bool TrimDuplicates;

	public int TimeZoneId;
}
