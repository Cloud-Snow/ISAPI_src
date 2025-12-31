using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class WebServiceCollection : ServiceCollection
{
	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public new WebService this[Guid serviceId] => (WebService)base[serviceId];

	internal WebServiceCollection(TopologyManager tm)
		: base(tm, WebService.ServiceClass)
	{
	}

	internal WebServiceCollection(TopologyManager tm, Server server)
		: base(tm, WebService.ServiceClass, server)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="webService"></param>
	public WebService Add(WebService webService)
	{
		return (WebService)Add((Service)webService);
	}
}
