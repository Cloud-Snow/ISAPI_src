using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class UserProfileService : Service
{
	/// <summary>Obsolete.</summary>
	public static readonly Guid ServiceClass = new Guid("{BD5FE65E-4FFE-42a7-940A-B7C64DD100D9}");

	internal UserProfileServiceInstance UserProfileServiceInstance => (UserProfileServiceInstance)PersistedObject;

	/// <summary>Obsolete.</summary>
	/// <param name="server"></param>
	public UserProfileService(Server server)
		: base(ServiceClass, null, server)
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			throw new ApplicationException("Farm is not properly configured.");
		}
		Microsoft.Office.Server.Administration.UserProfileService value = local.Services.GetValue<Microsoft.Office.Server.Administration.UserProfileService>(string.Empty);
		UserProfileServiceInstance persistedObject = new UserProfileServiceInstance(string.Empty, server.SPServer, value);
		Initialize(persistedObject);
	}

	internal UserProfileService(TopologyManager tm, UserProfileServiceInstance serviceInstance)
		: base(tm, ServiceClass, serviceInstance)
	{
	}
}
