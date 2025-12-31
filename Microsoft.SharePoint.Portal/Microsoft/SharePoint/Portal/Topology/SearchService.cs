using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SearchService : Service
{
	/// <summary>Obsolete.</summary>
	public static readonly Guid ServiceClass = new Guid("{D5CB65E0-6AD4-410F-A841-8DAC29BC93CF}");

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	public SearchService(Server server)
		: base(ServiceClass, null, server)
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			throw new ApplicationException("Farm is not properly configured.");
		}
		if (null == server.SPServer)
		{
			throw new ArgumentNullException("server");
		}
		if (server.SPServer.ServiceInstances == null)
		{
			throw new ArgumentNullException("server");
		}
		SearchServiceInstance value = server.SPServer.ServiceInstances.GetValue<SearchServiceInstance>();
		if (null == value)
		{
			throw new ApplicationException("Farm is not properly configured.");
		}
		Initialize(value);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	/// <param name="serviceInstance"></param>
	protected internal SearchService(TopologyManager tm, SearchServiceInstance serviceInstance)
		: base(tm, ServiceClass, serviceInstance)
	{
	}
}
