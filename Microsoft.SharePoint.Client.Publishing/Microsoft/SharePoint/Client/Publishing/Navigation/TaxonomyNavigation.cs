using System;

namespace Microsoft.SharePoint.Client.Publishing.Navigation;

[ScriptType("SP.Publishing.Navigation.TaxonomyNavigation", ServerTypeId = "{f3724139-55ed-4c05-8576-2c3830831c10}")]
public static class TaxonomyNavigation
{
	[Remote]
	public static WebNavigationSettings GetWebNavigationSettings(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		return new WebNavigationSettings(context, new ObjectPathStaticMethod(context, "{f3724139-55ed-4c05-8576-2c3830831c10}", "GetWebNavigationSettings", new object[1] { web }));
	}

	[Remote]
	public static NavigationTermSet GetTermSetForWeb(ClientRuntimeContext context, Web web, string siteMapProviderName, bool includeInheritedSettings)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		NavigationTermSet navigationTermSet = new NavigationTermSet(context, new ObjectPathStaticMethod(context, "{f3724139-55ed-4c05-8576-2c3830831c10}", "GetTermSetForWeb", new object[3] { web, siteMapProviderName, includeInheritedSettings }));
		navigationTermSet.Path.SetPendingReplace();
		ObjectIdentityQuery objectIdentityQuery = new ObjectIdentityQuery(navigationTermSet.Path);
		context.AddQueryIdAndResultObject(objectIdentityQuery.Id, navigationTermSet);
		context.AddQuery(objectIdentityQuery);
		return navigationTermSet;
	}

	[Remote]
	public static ClientResult<bool> SetCrawlAsFriendlyUrlPage(ClientRuntimeContext context, NavigationTerm navigationTerm, bool crawlAsFriendlyUrlPage)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{f3724139-55ed-4c05-8576-2c3830831c10}", "SetCrawlAsFriendlyUrlPage", new object[2] { navigationTerm, crawlAsFriendlyUrlPage });
		context.AddQuery(clientAction);
		ClientResult<bool> clientResult = new ClientResult<bool>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static ClientResult<int> GetNavigationLcidForWeb(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction clientAction = new ClientActionInvokeStaticMethod(context, "{f3724139-55ed-4c05-8576-2c3830831c10}", "GetNavigationLcidForWeb", new object[1] { web });
		context.AddQuery(clientAction);
		ClientResult<int> clientResult = new ClientResult<int>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public static void FlushSiteFromCache(ClientRuntimeContext context, Site site)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{f3724139-55ed-4c05-8576-2c3830831c10}", "FlushSiteFromCache", new object[1] { site });
		context.AddQuery(query);
	}

	[Remote]
	public static void FlushWebFromCache(ClientRuntimeContext context, Web web)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{f3724139-55ed-4c05-8576-2c3830831c10}", "FlushWebFromCache", new object[1] { web });
		context.AddQuery(query);
	}

	[Remote]
	public static void FlushTermSetFromCache(ClientRuntimeContext context, Web webForPermissions, Guid termStoreId, Guid termSetId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{f3724139-55ed-4c05-8576-2c3830831c10}", "FlushTermSetFromCache", new object[3] { webForPermissions, termStoreId, termSetId });
		context.AddQuery(query);
	}
}
