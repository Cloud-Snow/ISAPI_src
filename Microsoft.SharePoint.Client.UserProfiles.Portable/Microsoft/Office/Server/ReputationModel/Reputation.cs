using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.ReputationModel;

[ScriptType("Microsoft.Office.Server.ReputationModel.Reputation", ServerTypeId = "{d9c758a9-d32d-4c9c-ab60-46fd8b3c79b7}")]
public static class Reputation
{
	[Remote]
	public static ClientResult<int> SetLike(ClientRuntimeContext context, string listID, int itemID, bool like)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{d9c758a9-d32d-4c9c-ab60-46fd8b3c79b7}", "SetLike", new object[3] { listID, itemID, like });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<double> SetRating(ClientRuntimeContext context, string listID, int itemID, int rating)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{d9c758a9-d32d-4c9c-ab60-46fd8b3c79b7}", "SetRating", new object[3] { listID, itemID, rating });
		context.AddQuery(clientAction);
		ClientResult<double> clientResult = new ClientResult<double>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
