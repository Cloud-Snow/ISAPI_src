using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of service instances that are dependent on a service.</summary>
[Guid("B679C814-3031-4e2b-90E3-736EA3D978F7")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPServiceInstanceDependencyCollection : SPPersistedDependencyCollection<SPServiceInstance>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPServiceInstanceDependencyCollection" /> class.</summary>
	/// <param name="service">An <see cref="T:Microsoft.SharePoint.Administration.SPService" /> object that represents the service that the collection of service instances depends upon.</param>
	public SPServiceInstanceDependencyCollection(SPService service)
		: base((SPPersistedObject)service)
	{
	}
}
