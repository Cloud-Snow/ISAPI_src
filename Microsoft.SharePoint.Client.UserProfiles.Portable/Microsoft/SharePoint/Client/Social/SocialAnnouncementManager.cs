using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Client.WebParts;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialAnnouncementManager", ServerTypeId = "{9ae5a81a-a594-4ea0-a093-10b1b4053e61}")]
public static class SocialAnnouncementManager
{
	[Remote]
	public static IList<TileData> GetCurrentAnnouncements(ClientRuntimeContext context, string url)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{9ae5a81a-a594-4ea0-a093-10b1b4053e61}", "GetCurrentAnnouncements", new object[1] { url });
		context.AddQuery(clientAction);
		IList<TileData> list = new List<TileData>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<TileData>(list));
		return list;
	}
}
