using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents the exception that is thrown when the wrong account name format is encountered in an audience rule.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceWrongAccountNameFormatException : AudienceException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceWrongAccountNameFormatException" /> class with the specified error message.</summary>
	/// <param name="Message">Error message that explains the reason for the exception, or an empty string.</param>
	public AudienceWrongAccountNameFormatException(string Message)
		: base(Message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceWrongAccountNameFormatException" /> class with the specified error message and a reference to the inner exception that is the cause of this exception.</summary>
	/// <param name="Message">Error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public AudienceWrongAccountNameFormatException(string Message, Exception e)
		: base(Message)
	{
	}
}
