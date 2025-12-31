using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> objects.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWebApplicationCollection : SPPersistedChildCollection<SPWebApplication>
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplicationCollection" /> class.</summary>
	/// <param name="service">An <see cref="T:Microsoft.SharePoint.Administration.SPWebService" /> object that represents the Web service in which to create the Web application.</param>
	public SPWebApplicationCollection(SPWebService service)
		: base((SPPersistedObject)service)
	{
	}
}
