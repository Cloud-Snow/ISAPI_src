using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPOutboundMailServiceInstance" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPOutboundMailServiceInstanceCollection : SPPersistedChildCollection<SPOutboundMailServiceInstance>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPOutboundMailServiceInstanceCollection" /> class.</summary>
	/// <param name="server">An <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> object that represents the server on which to create the mail service instance collection.</param>
	public SPOutboundMailServiceInstanceCollection(SPServer server)
		: base((SPPersistedObject)server)
	{
	}
}
