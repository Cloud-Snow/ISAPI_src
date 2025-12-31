using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Packaging;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.TenantAppUtility", ServerTypeId = "{a7e15a67-957e-459b-8903-e1e42fa52ab1}")]
public static class TenantAppUtility
{
	[Remote]
	public static IList<TenantAppInformation> GetTenantAppInformationCollection(ClientRuntimeContext context, Web web, int lcid)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a7e15a67-957e-459b-8903-e1e42fa52ab1}", "GetTenantAppInformationCollection", new object[2] { web, lcid });
		context.AddQuery(clientAction);
		IList<TenantAppInformation> list = new List<TenantAppInformation>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<TenantAppInformation>(list));
		return list;
	}

	[Remote]
	public static AppIconInfo GetAppIcon(ClientRuntimeContext context, Web web, Guid appInstanceId, byte[] packageFingerprint)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppIconInfo(context, new ObjectPathStaticMethod(context, "{a7e15a67-957e-459b-8903-e1e42fa52ab1}", "GetAppIcon", new object[3] { web, appInstanceId, packageFingerprint }));
	}

	[Remote]
	public static TenantAppInstance GetTenantAppInstance(ClientRuntimeContext context, Web web, Guid appInstance)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new TenantAppInstance(context, new ObjectPathStaticMethod(context, "{a7e15a67-957e-459b-8903-e1e42fa52ab1}", "GetTenantAppInstance", new object[2] { web, appInstance }));
	}

	[Remote]
	public static AppDetails GetAppDetails(ClientRuntimeContext context, Web web, TenantAppInstance tenantAppInstance)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new AppDetails(context, new ObjectPathStaticMethod(context, "{a7e15a67-957e-459b-8903-e1e42fa52ab1}", "GetAppDetails", new object[2] { web, tenantAppInstance }));
	}

	[Remote]
	public static ClientArrayResult<string> GetAppPermissionDescriptions(ClientRuntimeContext context, Web web, TenantAppInstance tenantAppInstance)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{a7e15a67-957e-459b-8903-e1e42fa52ab1}", "GetAppPermissionDescriptions", new object[2] { web, tenantAppInstance });
		context.AddQuery(clientAction);
		ClientArrayResult<string> clientArrayResult = new ClientArrayResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientArrayResult);
		return clientArrayResult;
	}
}
