using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when an unknown error occurs.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MembershipException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipException" /> class.</summary>
	public MembershipException()
		: this("Exception is thrown from membership internal execution!")
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public MembershipException(string msg)
		: this(msg, null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.MembershipException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">An inner exception that is the cause of this exception.</param>
	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public MembershipException(string msg, Exception e)
		: base(msg, e)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}
}
