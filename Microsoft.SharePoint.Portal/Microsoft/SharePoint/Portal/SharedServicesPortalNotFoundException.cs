using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SharedServicesPortalNotFoundException : ApplicationException
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SharedServicesPortalNotFoundException()
		: base("The portal site that provides shared services does not exist")
	{
	}
}
