using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPApplicationPool" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPApplicationPoolCollection : SPPersistedChildCollection<SPApplicationPool>
{
	internal SPApplicationPoolCollection(SPWebService service)
		: base((SPPersistedObject)service)
	{
	}
}
