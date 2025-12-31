using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Throws an exception when a user tries to change audience data while audience rules are compiling.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceInCompilationException : AudienceException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceInCompilationException" /> class with a specified error message.</summary>
	/// <param name="Message">Error message that explains the reason for the exception, or an empty string.</param>
	public AudienceInCompilationException(string Message)
		: base(Message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceInCompilationException" /> class with a specified error message and a reference to the inner exception that is the cause of this exception.</summary>
	/// <param name="Message">Error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public AudienceInCompilationException(string Message, Exception e)
		: base(Message)
	{
	}
}
