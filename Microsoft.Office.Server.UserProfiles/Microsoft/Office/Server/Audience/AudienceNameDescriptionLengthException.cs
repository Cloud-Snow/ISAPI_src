using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents an exception that is thrown if the length of the audience name exceeds 50 characters or if the description exceeds 254 characters.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceNameDescriptionLengthException : AudienceException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceNameDescriptionLengthException" /> class.</summary>
	/// <param name="Message">An error message that explains the reason for the exception, or an empty string.</param>
	public AudienceNameDescriptionLengthException(string Message)
		: base(Message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceNameDescriptionLengthException" /> class.</summary>
	/// <param name="Message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">The inner exception that is the cause of this exception.
	/// </param>
	public AudienceNameDescriptionLengthException(string Message, Exception e)
		: base(Message)
	{
	}
}
