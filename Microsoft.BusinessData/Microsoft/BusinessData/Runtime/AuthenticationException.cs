using System;
using System.Runtime.Serialization;
using System.Security.Permissions;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Specifies the error that is thrown when the business data catalog encounters an authentication problem with the back end, such as rejected or expired credentials.
/// </summary>
[DataContract]
[Serializable]
public class AuthenticationException : CannotConnectException
{
	private Uri creadentialUrl;

	/// <summary>Gets the credential entry URI.</summary>
	/// <returns>The credential entry URI.</returns>
	public Uri CredentialEntryUrl => creadentialUrl;

	/// <summary>Initializes a new instance of the class.</summary>
	public AuthenticationException()
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message.</summary>
	/// <param name="message">The specified error message.</param>
	public AuthenticationException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message and a reference to the inner exception that caused this exception.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	/// <param name="inner">The inner exception that caused the current exception.</param>
	public AuthenticationException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message, a reference to the inner exception that caused this exception, and the URL that contains the credentials.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	/// <param name="inner">The inner exception that caused the current exception.</param>
	/// <param name="credentialEntryUrl">The URL that contains the credentials.</param>
	public AuthenticationException(string message, Exception inner, Uri credentialEntryUrl)
		: this(message, inner)
	{
		creadentialUrl = credentialEntryUrl;
	}

	/// <summary>Initializes a new instance of the class with serialized data.</summary>
	/// <param name="info">The serialization information that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The streaming context that contains contextual information about the source or destination.</param>
	protected AuthenticationException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			string text = info.GetString("credentialUrl");
			creadentialUrl = ((text != null) ? new Uri(text) : null);
		}
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221265;
	}

	/// <summary>Deserializes the exception object.</summary>
	/// <param name="info">The serialization information that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The streaming context that contains contextual information about the source or destination.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		info?.AddValue("credentialUrl", (creadentialUrl != null) ? creadentialUrl.ToString() : null);
	}
}
