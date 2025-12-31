using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.PropertyDictionary", ServerTypeId = "{481663d4-c3c5-422e-8e0a-a5af4c17e62d}")]
public class PropertyDictionary : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public PropertyDictionary(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public ClientObjectList<Property> GetEnumerator()
	{
		ClientRuntimeContext context = base.Context;
		return new ClientObjectList<Property>(context, new ObjectPathMethod(context, base.Path, "GetEnumerator", null));
	}
}
