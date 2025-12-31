using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SmtpService : Service
{
	/// <summary>Obsolete.</summary>
	public static readonly Guid ServiceClass = new Guid("{D5E1312C-5FD0-4731-BB17-041D6D246E96}");

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	public SmtpService(Server server)
		: base(ServiceClass, null, server)
	{
		SPOutboundMailServiceInstance persistedObject = new SPOutboundMailServiceInstance(string.Empty, server.SPServer);
		Initialize(persistedObject);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="tm"></param>
	/// <param name="serviceInstance"></param>
	protected internal SmtpService(TopologyManager tm, SPOutboundMailServiceInstance serviceInstance)
		: base(tm, ServiceClass, serviceInstance)
	{
	}
}
