using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Administration;

[ScriptType("Microsoft.SharePoint.Client.Search.Administration.DocumentCrawlLog", ServerTypeId = "{5c5cfd42-0712-4c00-ae49-23b33ba34ecc}")]
public class DocumentCrawlLog : ClientObject
{
	public DocumentCrawlLog(ClientRuntimeContext context, Site site)
		: this(context, new ObjectPathConstructor(context, "{5c5cfd42-0712-4c00-ae49-23b33ba34ecc}", new object[1] { site }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DocumentCrawlLog(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientResult<SimpleDataTable> GetCrawledUrls(bool getCountOnly, long maxRows, string queryString, bool isLike, int contentSourceID, int errorLevel, int errorID, DateTime startDateTime, DateTime endDateTime)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetCrawledUrls", new object[9] { getCountOnly, maxRows, queryString, isLike, contentSourceID, errorLevel, errorID, startDateTime, endDateTime });
		context.AddQuery(clientAction);
		ClientResult<SimpleDataTable> clientResult = new ClientResult<SimpleDataTable>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
