using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents an exception that is thrown when an error occurs during field value validation.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPFieldValidationException : SPException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldValidationException" /> class based on the specified information about serialization and streaming context.</summary>
	/// <param name="serializationInfo">A System.Runtime.Serialization.SerializationInfo object that contains data for serialization.</param>
	/// <param name="context">A System.Runtime.Serialization.StreamingContext object that provides information about the source and destination of a serialized stream.</param>
	protected SPFieldValidationException(SerializationInfo serializationInfo, StreamingContext context)
		: base(serializationInfo, context)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldValidationException" /> class.</summary>
	public SPFieldValidationException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldValidationException" /> class based on the specified message.</summary>
	/// <param name="message">A string that contains the message that explains the reason for the exception.</param>
	public SPFieldValidationException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldValidationException" /> class based on the specified message and error code.</summary>
	/// <param name="message">A string that contains the message that explains the reason for the exception.</param>
	/// <param name="errorCode">A 32-bit integer that specifies the error code.</param>
	public SPFieldValidationException(string message, int errorCode)
		: base(message)
	{
		base.HResult = errorCode;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldValidationException" /> class based on the specified message and exception.</summary>
	/// <param name="message">A string that contains the message that explains the reason for the exception.</param>
	/// <param name="innerException">A System.Exception object that represents the cause of the exception.</param>
	public SPFieldValidationException(string message, Exception innerException)
		: base(message, innerException)
	{
	}
}
