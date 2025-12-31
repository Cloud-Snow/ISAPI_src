using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class WebService : Service
{
	/// <summary>Obsolete.</summary>
	public static readonly Guid ServiceClass = new Guid("{1C65FF1A-2A7C-45B4-A79B-69D0197715AB}");

	internal PortalServiceInstance PortalServiceInstance => (PortalServiceInstance)PersistedObject;

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	public WebService(Server server)
		: base(ServiceClass, null, server)
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			throw new ApplicationException("Farm is not properly configured.");
		}
		PortalService value = local.Services.GetValue<PortalService>(string.Empty);
		PortalServiceInstance persistedObject = new PortalServiceInstance(server.SPServer, value);
		Initialize(persistedObject);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	/// <param name="serviceInstance"></param>
	protected internal WebService(TopologyManager tm, PortalServiceInstance serviceInstance)
		: base(tm, ServiceClass, serviceInstance)
	{
	}
}
