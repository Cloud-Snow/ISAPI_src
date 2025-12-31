using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.Search.REST;

[ClientCallableType(Name = "QueryResult", ValueObject = true, ClientLibraryTargets = ClientLibraryTargets.RESTful, ServerTypeId = "{5DA4B313-CA4A-4BC7-B9DE-98EA5F4E727B}")]
internal sealed class QueryResult
{
	[ClientCallable]
	public string QueryId { get; set; }

	[ClientCallable]
	public Guid QueryRuleId { get; set; }

	[ClientCallable]
	public Microsoft.Office.Server.Search.REST.RelevantResults RelevantResults { get; set; }

	[ClientCallable]
	public Microsoft.Office.Server.Search.REST.RefinementResults RefinementResults { get; set; }

	[ClientCallable]
	public Microsoft.Office.Server.Search.REST.SpecialTermResults SpecialTermResults { get; set; }

	[ClientCallable]
	public List<Microsoft.Office.Server.Search.REST.CustomResult> CustomResults { get; set; }
}
