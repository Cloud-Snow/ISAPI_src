using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppPrincipalName", ServerTypeId = "{2f631229-b71e-4ddf-83d6-96d290d0fc57}")]
public sealed class AppPrincipalName : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public AppPrincipalName(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static AppPrincipalName CreateFromNameIdentifier(ClientRuntimeContext context, string nameIdentifier)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppPrincipalName(context, new ObjectPathStaticMethod(context, "{2f631229-b71e-4ddf-83d6-96d290d0fc57}", "CreateFromNameIdentifier", new object[1] { nameIdentifier }));
	}

	[Remote]
	public static AppPrincipalName CreateFromAppPrincipalIdentifier(ClientRuntimeContext context, string appPrincipalIdentifier)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppPrincipalName(context, new ObjectPathStaticMethod(context, "{2f631229-b71e-4ddf-83d6-96d290d0fc57}", "CreateFromAppPrincipalIdentifier", new object[1] { appPrincipalIdentifier }));
	}
}
