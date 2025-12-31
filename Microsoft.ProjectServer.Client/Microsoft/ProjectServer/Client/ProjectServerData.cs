using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.ProjectServerData", ServerTypeId = "{377f41e2-2956-409e-a261-08e6826ac4bf}")]
public class ProjectServerData : ClientObject
{
	public ProjectServerData(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{377f41e2-2956-409e-a261-08e6826ac4bf}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ProjectServerData(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
