using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class IndexServiceCollection : ServiceCollection
{
	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public new IndexService this[Guid serviceId] => (IndexService)base[serviceId];

	internal IndexServiceCollection(TopologyManager tm)
		: base(tm, IndexService.ServiceClass)
	{
	}

	internal IndexServiceCollection(TopologyManager tm, Server server)
		: base(tm, IndexService.ServiceClass, server)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="indexService"></param>
	public IndexService Add(IndexService indexService)
	{
		return (IndexService)Add((Service)indexService);
	}
}
