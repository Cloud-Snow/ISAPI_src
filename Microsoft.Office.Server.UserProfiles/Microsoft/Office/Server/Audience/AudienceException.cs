using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents the base class for audience exceptions.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceException : ApplicationException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceException" /> class with the specified error message.</summary>
	/// <param name="Message">Error message that explains the reason for the exception, or an empty string.</param>
	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public AudienceException(string Message)
		: base(Message)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceException" /> class with the specified error message and a reference to the inner exception that is the cause of this exception.</summary>
	/// <param name="Message">Error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public AudienceException(string Message, Exception e)
		: base(Message, e)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}
}
