using System;

namespace Microsoft.Office.Server.Search.Query.Gateway;

internal interface ISearchGateway : IDisposable
{
	Microsoft.Office.Server.Search.Query.Gateway.SearchResult Search(Microsoft.Office.Server.Search.Query.Gateway.SearchRequest SearchRequest);
}
