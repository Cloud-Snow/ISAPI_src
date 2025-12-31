using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPWebServiceInstance" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWebServiceInstanceCollection : SPPersistedChildCollection<SPWebServiceInstance>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWebServiceInstanceCollection" /> class based on the specified server.</summary>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPWebServiceInstanceCollection" /> object that represents the physical server.</param>
	public SPWebServiceInstanceCollection(SPServer server)
		: base((SPPersistedObject)server)
	{
	}
}
