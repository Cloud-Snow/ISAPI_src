using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SearchServiceCollection : ServiceCollection
{
	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public new SearchService this[Guid serviceId] => (SearchService)base[serviceId];

	internal SearchServiceCollection(TopologyManager tm)
		: base(tm, SearchService.ServiceClass)
	{
	}

	internal SearchServiceCollection(TopologyManager tm, Server server)
		: base(tm, SearchService.ServiceClass, server)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="searchService"></param>
	public SearchService Add(SearchService searchService)
	{
		return (SearchService)Add((Service)searchService);
	}
}
