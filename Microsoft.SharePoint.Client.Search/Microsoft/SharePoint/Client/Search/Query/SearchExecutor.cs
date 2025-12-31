using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.SearchExecutor", ServerTypeId = "{8d2ac302-db2f-46fe-9015-872b35f15098}")]
public sealed class SearchExecutor : ClientObject
{
	public SearchExecutor(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{8d2ac302-db2f-46fe-9015-872b35f15098}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SearchExecutor(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientResult<ResultTableCollection> ExecuteQuery(Query query)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ExecuteQuery", new object[1] { query });
		context.AddQuery(clientAction);
		ClientResult<ResultTableCollection> clientResult = new ClientResult<ResultTableCollection>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<IDictionary<string, ResultTableCollection>> ExecuteQueries(string[] queryIds, Query[] queries, bool handleExceptions)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ExecuteQueries", new object[3] { queryIds, queries, handleExceptions });
		context.AddQuery(clientAction);
		ClientResult<IDictionary<string, ResultTableCollection>> clientResult = new ClientResult<IDictionary<string, ResultTableCollection>>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void RecordPageClick(string pageInfo, string clickType, int blockType, string clickedResultId, int subResultIndex, string immediacySourceId, string immediacyQueryString, string immediacyTitle, string immediacyUrl)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "RecordPageClick", new object[9] { pageInfo, clickType, blockType, clickedResultId, subResultIndex, immediacySourceId, immediacyQueryString, immediacyTitle, immediacyUrl });
		context.AddQuery(query);
	}

	[Remote]
	public IList<PopularQuery> ExportPopularQueries(Web web, Guid sourceId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ExportPopularQueries", new object[2] { web, sourceId });
		context.AddQuery(clientAction);
		IList<PopularQuery> list = new List<PopularQuery>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<PopularQuery>(list));
		return list;
	}
}
