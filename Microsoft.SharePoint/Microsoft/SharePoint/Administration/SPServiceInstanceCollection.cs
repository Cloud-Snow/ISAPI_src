using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPServiceInstance" /> objects.</summary>
[Guid("B089C872-3220-43C5-A503-833986C09275")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPServiceInstanceCollection : SPPersistedChildCollection<SPServiceInstance>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPServiceInstanceCollection" /> class.</summary>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the physical server on which the service instances run.</param>
	public SPServiceInstanceCollection(SPServer server)
		: base((SPPersistedObject)server)
	{
	}
}
