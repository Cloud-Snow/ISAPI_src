using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.RelatedItemManager", ServerTypeId = "{23af17db-2585-4d17-82a7-aa9e3fba099d}")]
public class RelatedItemManager : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public RelatedItemManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static ClientResult<RelatedItem[]> GetRelatedItems(ClientRuntimeContext context, string SourceListName, int SourceItemID)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{23af17db-2585-4d17-82a7-aa9e3fba099d}", "GetRelatedItems", new object[2] { SourceListName, SourceItemID });
		context.AddQuery(clientAction);
		ClientResult<RelatedItem[]> clientResult = new ClientResult<RelatedItem[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<RelatedItem[]> GetPageOneRelatedItems(ClientRuntimeContext context, string SourceListName, int SourceItemID)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{23af17db-2585-4d17-82a7-aa9e3fba099d}", "GetPageOneRelatedItems", new object[2] { SourceListName, SourceItemID });
		context.AddQuery(clientAction);
		ClientResult<RelatedItem[]> clientResult = new ClientResult<RelatedItem[]>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static void AddSingleLink(ClientRuntimeContext context, string SourceListName, int SourceItemID, string SourceWebUrl, string TargetListName, int TargetItemID, string TargetWebUrl, bool TryAddReverseLink)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{23af17db-2585-4d17-82a7-aa9e3fba099d}", "AddSingleLink", new object[7] { SourceListName, SourceItemID, SourceWebUrl, TargetListName, TargetItemID, TargetWebUrl, TryAddReverseLink });
		context.AddQuery(query);
	}

	[Remote]
	public static void AddSingleLinkToUrl(ClientRuntimeContext context, string SourceListName, int SourceItemID, string TargetItemUrl, bool TryAddReverseLink)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{23af17db-2585-4d17-82a7-aa9e3fba099d}", "AddSingleLinkToUrl", new object[4] { SourceListName, SourceItemID, TargetItemUrl, TryAddReverseLink });
		context.AddQuery(query);
	}

	[Remote]
	public static void AddSingleLinkFromUrl(ClientRuntimeContext context, string SourceItemUrl, string TargetListName, int TargetItemID, bool TryAddReverseLink)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{23af17db-2585-4d17-82a7-aa9e3fba099d}", "AddSingleLinkFromUrl", new object[4] { SourceItemUrl, TargetListName, TargetItemID, TryAddReverseLink });
		context.AddQuery(query);
	}

	[Remote]
	public static void DeleteSingleLink(ClientRuntimeContext context, string SourceListName, int SourceItemID, string SourceWebUrl, string TargetListName, int TargetItemID, string TargetWebUrl, bool TryDeleteReverseLink)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{23af17db-2585-4d17-82a7-aa9e3fba099d}", "DeleteSingleLink", new object[7] { SourceListName, SourceItemID, SourceWebUrl, TargetListName, TargetItemID, TargetWebUrl, TryDeleteReverseLink });
		context.AddQuery(query);
	}
}
