using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Represents an exception thrown when the command line syntax is incorrect.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CommandLineSyntaxException : Exception
{
	/// <summary>Initializes a new instance of the CommandLineSyntaxException class.</summary>
	public CommandLineSyntaxException()
	{
	}

	/// <summary>Initializes a new instance of the CommandLineSyntaxException class.
	/// </summary>
	/// <param name="message">The error message associated with the exception.</param>
	public CommandLineSyntaxException(string message)
		: base(message)
	{
	}

	/// <summary>Creates a CommandLineSyntaxException object.</summary>
	/// <param name="message">The error message associated with the exception.</param>
	/// <param name="innerException">An exception that connects to the current exception.</param>
	public CommandLineSyntaxException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	private CommandLineSyntaxException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
