using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedPostOptionCollection", ServerTypeId = "{1bb6d79b-01e1-4b96-b876-a6b3a8ba1658}")]
public class MicrofeedPostOptionCollection : ClientObjectCollection<MicrofeedPostOptions>
{
	public MicrofeedPostOptionCollection(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{1bb6d79b-01e1-4b96-b876-a6b3a8ba1658}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MicrofeedPostOptionCollection(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
