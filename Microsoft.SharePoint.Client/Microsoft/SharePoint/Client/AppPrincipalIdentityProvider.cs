using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppPrincipalIdentityProvider", ServerTypeId = "{3cc457ae-d404-4747-8b95-c6f86bfd1842}")]
public sealed class AppPrincipalIdentityProvider : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public AppPrincipalIdentityProvider(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static AppPrincipalIdentityProvider GetExternal(ClientRuntimeContext Context)
	{
		object value = null;
		if (!Context.StaticObjects.TryGetValue("Microsoft$SharePoint$SPAppPrincipalIdentityProvider$External", out value))
		{
			value = new AppPrincipalIdentityProvider(Context, new ObjectPathStaticProperty(Context, "{3cc457ae-d404-4747-8b95-c6f86bfd1842}", "External"));
			Context.StaticObjects["Microsoft$SharePoint$SPAppPrincipalIdentityProvider$External"] = value;
		}
		return (AppPrincipalIdentityProvider)value;
	}
}
