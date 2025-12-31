using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WebControls;

[ScriptType("Microsoft.SharePoint.WebControls.ModuleLink", ServerTypeId = "{6585cbbd-fb91-45e7-b687-08d8cd8ff94c}")]
public sealed class ModuleLink : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public ModuleLink(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static ResourceManifestInformation GetResourceManifestInformation(ClientRuntimeContext context, Microsoft.SharePoint.Client.Web web, string manifestName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ResourceManifestInformation(context, new ObjectPathStaticMethod(context, "{6585cbbd-fb91-45e7-b687-08d8cd8ff94c}", "GetResourceManifestInformation", new object[2] { web, manifestName }));
	}
}
