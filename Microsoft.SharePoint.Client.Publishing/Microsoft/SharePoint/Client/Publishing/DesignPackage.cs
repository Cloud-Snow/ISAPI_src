using System;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.DesignPackage", ServerTypeId = "{d21214d9-63f5-488b-a665-2b7f9abc1604}")]
public static class DesignPackage
{
	[Remote]
	public static void Install(ClientRuntimeContext context, Site site, DesignPackageInfo info, string path)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{d21214d9-63f5-488b-a665-2b7f9abc1604}", "Install", new object[3] { site, info, path });
		context.AddQuery(query);
	}

	[Remote]
	public static void UnInstall(ClientRuntimeContext context, Site site, DesignPackageInfo info)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{d21214d9-63f5-488b-a665-2b7f9abc1604}", "UnInstall", new object[2] { site, info });
		context.AddQuery(query);
	}

	[Remote]
	public static void Apply(ClientRuntimeContext context, Site site, DesignPackageInfo info)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{d21214d9-63f5-488b-a665-2b7f9abc1604}", "Apply", new object[2] { site, info });
		context.AddQuery(query);
	}

	[Remote]
	public static ClientResult<DesignPackageInfo> ExportEnterprise(ClientRuntimeContext context, Site site, bool includeSearchConfiguration)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{d21214d9-63f5-488b-a665-2b7f9abc1604}", "ExportEnterprise", new object[2] { site, includeSearchConfiguration });
		context.AddQuery(clientAction);
		ClientResult<DesignPackageInfo> clientResult = new ClientResult<DesignPackageInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<DesignPackageInfo> ExportSmallBusiness(ClientRuntimeContext context, Site site, string packageName, bool includeSearchConfiguration)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{d21214d9-63f5-488b-a665-2b7f9abc1604}", "ExportSmallBusiness", new object[3] { site, packageName, includeSearchConfiguration });
		context.AddQuery(clientAction);
		ClientResult<DesignPackageInfo> clientResult = new ClientResult<DesignPackageInfo>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}
}
