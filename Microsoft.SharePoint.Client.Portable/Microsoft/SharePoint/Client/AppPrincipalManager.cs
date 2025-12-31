using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppPrincipalManager", ServerTypeId = "{1daee121-93ea-40e6-aad2-15252287f09a}")]
public sealed class AppPrincipalManager : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public AppPrincipalManager(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public AppPrincipal LookupAppPrincipal(AppPrincipalIdentityProvider identityProvider, AppPrincipalName appPrincipalName)
	{
		ClientRuntimeContext context = base.Context;
		return new AppPrincipal(context, new ObjectPathMethod(context, base.Path, "LookupAppPrincipal", new object[2] { identityProvider, appPrincipalName }));
	}

	[Remote]
	public void DeleteAppPrincipal(AppPrincipal appPrincipal)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteAppPrincipal", new object[1] { appPrincipal });
		context.AddQuery(query);
	}

	[Remote]
	public void AddAppPrincipalCredential(AppPrincipal appPrincipal, AppPrincipalCredential credential)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "AddAppPrincipalCredential", new object[2] { appPrincipal, credential });
		context.AddQuery(query);
	}

	[Remote]
	public static AppPrincipalManager GetManager(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppPrincipalManager(context, new ObjectPathStaticMethod(context, "{1daee121-93ea-40e6-aad2-15252287f09a}", "GetManager", new object[1] { web }));
	}

	[Remote]
	public AppPrincipal CreateAppPrincipal(ExternalAppPrincipalCreationParameters parameters)
	{
		ClientRuntimeContext context = base.Context;
		AppPrincipal appPrincipal = new AppPrincipal(context, new ObjectPathMethod(context, base.Path, "CreateAppPrincipal", new object[1] { parameters }));
		appPrincipal.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(appPrincipal.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, appPrincipal);
		context.AddQuery(objectIdentityQuery);
		return appPrincipal;
	}

	[Remote]
	public ClientResult<AppPrincipalConfiguration> GetAppPrincipalConfiguration(AppPrincipal appPrincipal)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetAppPrincipalConfiguration", new object[1] { appPrincipal });
		context.AddQuery(clientAction);
		ClientResult<AppPrincipalConfiguration> clientResult = new ClientResult<AppPrincipalConfiguration>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void SetAppPrincipalConfiguration(AppPrincipalConfiguration appPrincipalConfiguration)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "SetAppPrincipalConfiguration", new object[1] { appPrincipalConfiguration });
		context.AddQuery(query);
	}

	[Remote]
	public IEnumerable<AppPrincipalCredentialReference> GetAppPrincipalCredentials(AppPrincipal appPrincipal)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetAppPrincipalCredentials", new object[1] { appPrincipal });
		context.AddQuery(clientAction);
		IEnumerable<AppPrincipalCredentialReference> enumerable = new List<AppPrincipalCredentialReference>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<AppPrincipalCredentialReference>((IList<AppPrincipalCredentialReference>)enumerable));
		return enumerable;
	}

	[Remote]
	public void DeleteAppPrincipalCredential(AppPrincipalCredentialReference credentialReference)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteAppPrincipalCredential", new object[1] { credentialReference });
		context.AddQuery(query);
	}
}
