using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPDatabaseServiceInstance" /> objects.</summary>
[Guid("7E394E82-FBED-4529-BC8E-A17E54EFCAB7")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDatabaseServiceInstanceCollection : SPPersistedChildCollection<SPDatabaseServiceInstance>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDatabaseServiceInstanceCollection" /> class.</summary>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the server.</param>
	public SPDatabaseServiceInstanceCollection(SPServer server)
		: base((SPPersistedObject)server)
	{
	}
}
