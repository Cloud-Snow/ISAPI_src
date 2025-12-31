using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents an exception that is thrown when the Audience account name is not valid.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceAccountNameNotResolvedException : AudienceException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceAccountNameNotResolvedException" /> class.</summary>
	/// <param name="Message">An error message that explains the reason for the exception, or an empty string.</param>
	public AudienceAccountNameNotResolvedException(string Message)
		: base(Message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceAccountNameNotResolvedException" /> class.</summary>
	/// <param name="Message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">An inner exception that is the cause of this exception.</param>
	public AudienceAccountNameNotResolvedException(string Message, Exception e)
		: base(Message)
	{
	}
}
