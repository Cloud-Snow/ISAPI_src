using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TeamWebServiceCollection : ServiceCollection
{
	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public new TeamWebService this[Guid serviceId] => (TeamWebService)base[serviceId];

	internal TeamWebServiceCollection(TopologyManager tm)
		: base(tm, TeamWebService.ServiceClass)
	{
	}

	internal TeamWebServiceCollection(TopologyManager tm, Server server)
		: base(tm, TeamWebService.ServiceClass, server)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="teamWebService"></param>
	public TeamWebService Add(TeamWebService teamWebService)
	{
		return (TeamWebService)Add((Service)teamWebService);
	}
}
