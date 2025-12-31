using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Administration;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class PortalServiceInstanceCollection : SPPersistedChildCollection<PortalServiceInstance>
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="server"></param>
	public PortalServiceInstanceCollection(SPServer server)
		: base((SPPersistedObject)server)
	{
	}
}
