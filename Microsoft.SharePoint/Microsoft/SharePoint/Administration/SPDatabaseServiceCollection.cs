using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPDatabaseService" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDatabaseServiceCollection : SPPersistedChildCollection<SPDatabaseService>
{
	/// <summary>Inititializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDatabaseServiceCollection" /> class.</summary>
	/// <param name="farm">An <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> object that represents the server farm.</param>
	public SPDatabaseServiceCollection(SPFarm farm)
		: base((SPPersistedObject)farm)
	{
	}
}
