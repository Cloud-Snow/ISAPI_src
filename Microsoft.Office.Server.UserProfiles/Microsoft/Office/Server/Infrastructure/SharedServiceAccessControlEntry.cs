using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Infrastructure;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SharedServiceAccessControlEntry
{
	private string identityName;

	private SharedServiceRights rightsMask;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string IdentityName => identityName;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SharedServiceRights Rights => rightsMask;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="identityName"></param>
	public SharedServiceAccessControlEntry(string identityName)
	{
		if (identityName == null)
		{
			throw new ArgumentNullException("identityName");
		}
		this.identityName = identityName;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="identityName"></param>
	/// <param name="rights"></param>
	public SharedServiceAccessControlEntry(string identityName, SharedServiceRights rights)
	{
		if (identityName == null)
		{
			throw new ArgumentNullException("identityName");
		}
		this.identityName = identityName;
		rightsMask = rights;
	}
}
