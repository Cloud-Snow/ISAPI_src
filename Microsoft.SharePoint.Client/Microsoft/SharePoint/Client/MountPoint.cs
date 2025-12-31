using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.MountPoint", ServerTypeId = "{0489cfad-ccd4-422d-9014-be0f150e4389}")]
public static class MountPoint
{
	[Remote]
	public static void CreateMountPoint(ClientRuntimeContext context, Folder folder, string name, Guid targetSiteId, Guid targetWebId, Guid targetUniqueId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{0489cfad-ccd4-422d-9014-be0f150e4389}", "CreateMountPoint", new object[5] { folder, name, targetSiteId, targetWebId, targetUniqueId });
		context.AddQuery(query);
	}

	[Remote]
	public static MountedFolderInfo GetMountedFolderInfo(ClientRuntimeContext context, Guid targetSiteId, Guid targetWebId, Guid targetUniqueId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new MountedFolderInfo(context, new ObjectPathStaticMethod(context, "{0489cfad-ccd4-422d-9014-be0f150e4389}", "GetMountedFolderInfo", new object[3] { targetSiteId, targetWebId, targetUniqueId }));
	}

	[Remote]
	public static IEnumerable<string> GetMountedFolderUrls(ClientRuntimeContext context, List list)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{0489cfad-ccd4-422d-9014-be0f150e4389}", "GetMountedFolderUrls", new object[1] { list });
		context.AddQuery(clientAction);
		IEnumerable<string> enumerable = new List<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<string>((IList<string>)enumerable));
		return enumerable;
	}
}
