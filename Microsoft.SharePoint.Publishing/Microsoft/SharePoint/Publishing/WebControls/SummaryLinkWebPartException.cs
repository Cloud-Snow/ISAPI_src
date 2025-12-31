using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents errors that occur during <see cref="T:Microsoft.SharePoint.Publishing.WebControls.SummaryLinkWebPart" /> execution.
/// </summary>
[Serializable]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SummaryLinkWebPartException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.SummaryLinkWebPartException" /> class.</summary>
	public SummaryLinkWebPartException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.SummaryLinkWebPartException" /> class with a specified error message.</summary>
	/// <param name="message">Message that describes the error.</param>
	public SummaryLinkWebPartException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.WebControls.SummaryLinkWebPartException" /> class with a specified error message and a reference to the inner exception that is the cause of this exception.</summary>
	/// <param name="message">Error message that explains the exception.</param>
	/// <param name="innerException">Exception that is the cause of the current exception. If the <paramref name="innerException" /> parameter is not a null reference, the current exception is raised in a catch block that handles the inner exception.</param>
	public SummaryLinkWebPartException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	private SummaryLinkWebPartException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
