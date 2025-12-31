using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPProcessIdentity" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPProcessIdentityCollection : SPPersistedChildCollection<SPProcessIdentity>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPProcessIdentityCollection" /> class that represents the process identities used by the specified service.</summary>
	/// <param name="persistedObject">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object.</param>
	public SPProcessIdentityCollection(SPPersistedObject persistedObject)
		: base(persistedObject)
	{
	}
}
