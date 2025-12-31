using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserProfileServiceCollection : ServiceCollection
{
	/// <summary>Obsolete.</summary>
	/// <param name="serviceId"></param>
	public new UserProfileService this[Guid serviceId] => (UserProfileService)base[serviceId];

	internal UserProfileServiceCollection(TopologyManager tm)
		: base(tm, UserProfileService.ServiceClass)
	{
	}

	internal UserProfileServiceCollection(TopologyManager tm, Server server)
		: base(tm, UserProfileService.ServiceClass, server)
	{
	}

	/// <summary>Obsolete.</summary>
	/// <param name="UserProfileService"></param>
	public UserProfileService Add(UserProfileService UserProfileService)
	{
		return (UserProfileService)Add((Service)UserProfileService);
	}
}
