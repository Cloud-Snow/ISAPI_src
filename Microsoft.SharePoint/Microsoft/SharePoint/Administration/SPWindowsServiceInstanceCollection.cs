using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPWindowsServiceInstance" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWindowsServiceInstanceCollection : SPPersistedChildCollection<SPWindowsServiceInstance>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWindowsServiceInstanceCollection" /> class.</summary>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the server.</param>
	public SPWindowsServiceInstanceCollection(SPServer server)
		: base((SPPersistedObject)server)
	{
	}
}
