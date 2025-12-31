using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPDatabase" /> objects.</summary>
[Guid("B8AAC2DE-4DD1-49fa-8D6C-B369ED1B906E")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDatabaseCollection : SPPersistedChildCollection<SPDatabase>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDatabaseCollection" /> class.</summary>
	/// <param name="service">An <see cref="T:Microsoft.SharePoint.Administration.SPDatabaseServiceInstance" /> object representing the database service instance that is supported by the collection.</param>
	public SPDatabaseCollection(SPDatabaseServiceInstance service)
		: base((SPPersistedObject)service)
	{
	}
}
