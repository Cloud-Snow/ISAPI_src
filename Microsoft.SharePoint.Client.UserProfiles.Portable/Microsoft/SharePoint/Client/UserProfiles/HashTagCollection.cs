using System.ComponentModel;

namespace Microsoft.SharePoint.Client.UserProfiles;

[ScriptType("SP.UserProfiles.HashTagCollection", ServerTypeId = "{fe04af02-93fa-4fe5-aceb-844a6b4721d8}")]
public class HashTagCollection : ClientObjectCollection<HashTag>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public HashTagCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
