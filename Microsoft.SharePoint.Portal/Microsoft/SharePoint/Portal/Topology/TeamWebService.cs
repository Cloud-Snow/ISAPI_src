using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TeamWebService : Service
{
	/// <summary>Obsolete.</summary>
	public static readonly Guid ServiceClass = new Guid("{B660ABD4-11B2-4BCC-A178-7566F0ECCAF3}");

	internal SPWebServiceInstance SPWebServiceInstance => (SPWebServiceInstance)PersistedObject;

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	public TeamWebService(Server server)
		: base(ServiceClass, null, server)
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			throw new ApplicationException("Farm is not properly configured.");
		}
		SPWebService value = local.Services.GetValue<SPWebService>(string.Empty);
		SPWebServiceInstance persistedObject = new SPWebServiceInstance(string.Empty, server.SPServer, value);
		Initialize(persistedObject);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	/// <param name="serviceInstance"></param>
	protected internal TeamWebService(TopologyManager tm, SPWebServiceInstance serviceInstance)
		: base(tm, ServiceClass, serviceInstance)
	{
	}
}
