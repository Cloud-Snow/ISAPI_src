using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the exception that is thrown when the requested <see cref="T:Microsoft.Office.Server.UserProfiles.OrganizationProfile" /> object cannot be found.</summary>
[Obsolete("This class is no longer supported.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class OrganizationNotFoundException : UserProfileException
{
	public OrganizationNotFoundException()
	{
	}

	/// <param name="msg"></param>
	public OrganizationNotFoundException(string msg)
		: base(msg)
	{
	}

	/// <param name="msg"></param>
	/// <param name="e"></param>
	public OrganizationNotFoundException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected OrganizationNotFoundException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
