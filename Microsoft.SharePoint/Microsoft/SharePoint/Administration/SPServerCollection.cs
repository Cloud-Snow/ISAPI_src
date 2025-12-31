using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPServerCollection : SPPersistedChildCollection<SPServer>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPServerCollection" /> class based on the specified server farm.</summary>
	/// <param name="farm">An <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> object that represents the server farm. </param>
	public SPServerCollection(SPFarm farm)
		: base((SPPersistedObject)farm)
	{
	}
}
