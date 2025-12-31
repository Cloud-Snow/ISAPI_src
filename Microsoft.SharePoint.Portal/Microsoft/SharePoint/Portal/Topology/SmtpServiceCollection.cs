using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SmtpServiceCollection : ServiceCollection
{
	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public new SmtpService this[Guid serviceId] => (SmtpService)base[serviceId];

	internal SmtpServiceCollection(TopologyManager tm)
		: base(tm, SmtpService.ServiceClass)
	{
	}

	internal SmtpServiceCollection(TopologyManager tm, Server server)
		: base(tm, SmtpService.ServiceClass, server)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="smtpService"></param>
	public SmtpService Add(SmtpService smtpService)
	{
		return (SmtpService)Add((Service)smtpService);
	}
}
