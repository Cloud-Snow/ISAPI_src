using System;

namespace Microsoft.SharePoint.Client.Utilities;

[ScriptType("SP.Utilities.WopiHostUtility", ServerTypeId = "{d695593a-d289-4151-9c0f-5aa5c350e98a}")]
public static class WopiHostUtility
{
	[Remote]
	public static WopiProperties GetWopiTargetPropertiesByUrl(ClientRuntimeContext context, string fileUrl, SPWOPIFrameAction requestedAction)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new WopiProperties(context, new ObjectPathStaticMethod(context, "{d695593a-d289-4151-9c0f-5aa5c350e98a}", "GetWopiTargetPropertiesByUrl", new object[2] { fileUrl, requestedAction }));
	}
}
