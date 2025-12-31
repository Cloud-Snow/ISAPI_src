using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents the exception thrown when an error occurs when executing an audience operation, such as creating, removing, or updating an audience.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceExecutionException : AudienceException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceExecutionException" /> class with the specified error message. </summary>
	/// <param name="Message">Error message that explains the reason for the exception, or an empty string.</param>
	public AudienceExecutionException(string Message)
		: base(Message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceExecutionException" /> class with the specified error message and a reference to the inner exception that is the cause of this exception.</summary>
	/// <param name="Message">Error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public AudienceExecutionException(string Message, Exception e)
		: base(Message)
	{
	}
}
