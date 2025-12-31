using System;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.SiteServicesAddins", ServerTypeId = "{31738358-baad-400c-9678-b5528c432ab5}")]
public static class SiteServicesAddins
{
	[Remote]
	public static AddinSettings GetSettings(ClientRuntimeContext context, Guid addinId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AddinSettings(context, new ObjectPathStaticMethod(context, "{31738358-baad-400c-9678-b5528c432ab5}", "GetSettings", new object[1] { addinId }));
	}

	[Remote]
	public static void SetSettings(ClientRuntimeContext context, AddinSettings addin)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{31738358-baad-400c-9678-b5528c432ab5}", "SetSettings", new object[1] { addin });
		context.AddQuery(query);
	}

	[Remote]
	public static void DeleteSettings(ClientRuntimeContext context, Guid addinId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{31738358-baad-400c-9678-b5528c432ab5}", "DeleteSettings", new object[1] { addinId });
		context.AddQuery(query);
	}

	[Remote]
	public static AddinPlugin GetPlugin(ClientRuntimeContext context, string pluginName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AddinPlugin(context, new ObjectPathStaticMethod(context, "{31738358-baad-400c-9678-b5528c432ab5}", "GetPlugin", new object[1] { pluginName }));
	}

	[Remote]
	public static void SetPlugin(ClientRuntimeContext context, AddinPlugin plugin)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{31738358-baad-400c-9678-b5528c432ab5}", "SetPlugin", new object[1] { plugin });
		context.AddQuery(query);
	}

	[Remote]
	public static void DeletePlugin(ClientRuntimeContext context, string pluginName)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{31738358-baad-400c-9678-b5528c432ab5}", "DeletePlugin", new object[1] { pluginName });
		context.AddQuery(query);
	}
}
