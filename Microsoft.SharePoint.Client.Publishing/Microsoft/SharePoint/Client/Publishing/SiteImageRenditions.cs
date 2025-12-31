using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.SiteImageRenditions", ServerTypeId = "{324675a4-aa0d-47db-a937-c2e5dc53457e}")]
public static class SiteImageRenditions
{
	[Remote]
	public static IList<ImageRendition> GetRenditions(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{324675a4-aa0d-47db-a937-c2e5dc53457e}", "GetRenditions", null);
		context.AddQuery(clientAction);
		IList<ImageRendition> list = new List<ImageRendition>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<ImageRendition>(list));
		return list;
	}

	[Remote]
	public static void SetRenditions(ClientRuntimeContext context, IList<ImageRendition> renditions)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{324675a4-aa0d-47db-a937-c2e5dc53457e}", "SetRenditions", new object[1] { renditions });
		context.AddQuery(query);
	}
}
