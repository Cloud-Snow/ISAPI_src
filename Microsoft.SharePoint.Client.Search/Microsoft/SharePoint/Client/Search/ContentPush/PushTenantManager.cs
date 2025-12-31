using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.ContentPush;

[ScriptType("Microsoft.SharePoint.Client.Search.ContentPush.PushTenantManager", ServerTypeId = "{098ad99c-6f30-478b-9ea7-f8c3ab3f0083}")]
public sealed class PushTenantManager : ClientObject
{
	public PushTenantManager(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{098ad99c-6f30-478b-9ea7-f8c3ab3f0083}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PushTenantManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public void PreparePushTenant()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "PreparePushTenant", null);
		context.AddQuery(query);
	}

	[Remote]
	public PushTenantServiceInfo GetPushServiceInfo()
	{
		ClientRuntimeContext context = base.Context;
		return new PushTenantServiceInfo(context, new ObjectPathMethod(context, base.Path, "GetPushServiceInfo", null));
	}
}
