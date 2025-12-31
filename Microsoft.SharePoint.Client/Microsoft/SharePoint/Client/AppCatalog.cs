using System;
using Microsoft.SharePoint.Packaging;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppCatalog", ServerTypeId = "{79cdee9f-257e-423b-9e94-e6404659f7ea}")]
public static class AppCatalog
{
	[Remote]
	public static ClientObjectList<AppInstance> GetAppInstances(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ClientObjectList<AppInstance>(context, new ObjectPathStaticMethod(context, "{79cdee9f-257e-423b-9e94-e6404659f7ea}", "GetAppInstances", new object[1] { web }));
	}

	[Remote]
	public static AppInstance GetAppInstance(ClientRuntimeContext context, Web web, Guid appInstanceId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppInstance(context, new ObjectPathStaticMethod(context, "{79cdee9f-257e-423b-9e94-e6404659f7ea}", "GetAppInstance", new object[2] { web, appInstanceId }));
	}

	[Remote]
	public static ClientObjectList<AppInstance> GetDeveloperSiteAppInstancesByIds(ClientRuntimeContext context, Site site, Guid[] appInstanceIds)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new ClientObjectList<AppInstance>(context, new ObjectPathStaticMethod(context, "{79cdee9f-257e-423b-9e94-e6404659f7ea}", "GetDeveloperSiteAppInstancesByIds", new object[2] { site, appInstanceIds }));
	}

	[Remote]
	public static ClientResult<bool> IsAppSideloadingEnabled(ClientRuntimeContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{79cdee9f-257e-423b-9e94-e6404659f7ea}", "IsAppSideloadingEnabled", null);
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static AppDetails GetAppDetails(ClientRuntimeContext context, Web web, AppInstance appInstance)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppDetails(context, new ObjectPathStaticMethod(context, "{79cdee9f-257e-423b-9e94-e6404659f7ea}", "GetAppDetails", new object[2] { web, appInstance }));
	}

	[Remote]
	public static ClientArrayResult<string> GetAppPermissionDescriptions(ClientRuntimeContext context, Web web, AppInstance appInstance)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{79cdee9f-257e-423b-9e94-e6404659f7ea}", "GetAppPermissionDescriptions", new object[2] { web, appInstance });
		context.AddQuery(clientAction);
		ClientArrayResult<string> clientArrayResult = new ClientArrayResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientArrayResult);
		return clientArrayResult;
	}
}
