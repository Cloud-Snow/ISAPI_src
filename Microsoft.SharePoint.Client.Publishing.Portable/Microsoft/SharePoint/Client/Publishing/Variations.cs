using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.Variations", ServerTypeId = "{1339cd8a-5dc8-4932-9bb3-32a5bc2c0d48}")]
public sealed class Variations : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public Variations(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static ClientObjectList<VariationLabel> GetLabels(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ClientObjectList<VariationLabel>(context, new ObjectPathStaticMethod(context, "{1339cd8a-5dc8-4932-9bb3-32a5bc2c0d48}", "GetLabels", null));
	}

	[Remote]
	public static ClientResult<string> GetPeerUrl(ClientRuntimeContext context, string currentUrl, string labelTitle)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{1339cd8a-5dc8-4932-9bb3-32a5bc2c0d48}", "GetPeerUrl", new object[2] { currentUrl, labelTitle });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static void UpdateListItems(ClientRuntimeContext context, Guid listId, int[] itemIds)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{1339cd8a-5dc8-4932-9bb3-32a5bc2c0d48}", "UpdateListItems", new object[2] { listId, itemIds });
		context.AddQuery(query);
	}
}
