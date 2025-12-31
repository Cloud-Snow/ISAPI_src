using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Social;

[ScriptType("SP.Social.SocialRestFeedManager", ServerTypeId = "{0756d6a9-6830-4161-991d-e3cec6c94e22}")]
public sealed class SocialRestFeedManager : ClientObject
{
	public SocialRestFeedManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{0756d6a9-6830-4161-991d-e3cec6c94e22}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SocialRestFeedManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}
}
