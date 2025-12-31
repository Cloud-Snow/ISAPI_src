using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.Infrastructure;

[ScriptType("SP.BusinessData.Infrastructure.ExternalSubscriptionStore", ServerTypeId = "{b5d4dfa9-e948-4068-a32b-012eea5a1a61}")]
public class ExternalSubscriptionStore : ClientObject
{
	public ExternalSubscriptionStore(ClientRuntimeContext context, Microsoft.SharePoint.Client.Web web)
		: this(context, new ObjectPathConstructor(context, "{b5d4dfa9-e948-4068-a32b-012eea5a1a61}", new object[1] { web }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ExternalSubscriptionStore(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void IndexStore()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "IndexStore", null);
		context.AddQuery(query);
	}
}
