using System;
using System.Runtime.Serialization;
using System.Security.Permissions;

namespace Microsoft.BusinessData.Runtime;

/// <summary>Thrown when a single sign-on (SSO) related authentication problem occurs, such as when credentials obtained from SSO are being rejected by the back end.</summary>
[DataContract]
[Serializable]
public class SsoAuthenticationException : AuthenticationException
{
	private string application;

	/// <summary>Gets the target application.</summary>
	/// <returns>The target application.</returns>
	public string TargetApplication => application;

	/// <summary>Initializes a new instance of the class.</summary>
	public SsoAuthenticationException()
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message.</summary>
	/// <param name="message">The specified error message.</param>
	public SsoAuthenticationException(string message)
		: base(message)
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message and a reference to the inner exception that caused this exception.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	/// <param name="inner">The inner exception that caused the current exception.</param>
	public SsoAuthenticationException(string message, Exception inner)
		: base(message, inner)
	{
	}

	/// <summary>Initializes a new instance of the class with a specified error message, a reference to the inner exception that caused this exception, and the URL that contains the credentials.</summary>
	/// <param name="message">The error message that explains the reason for the exception.</param>
	/// <param name="inner">The inner exception that caused the current exception.</param>
	/// <param name="targetApplication">The target application.</param>
	/// <param name="credentialEntryUrl">The URL that contains the credentials.</param>
	public SsoAuthenticationException(string message, Exception inner, string targetApplication, Uri credentialEntryUrl)
		: base(message, inner, credentialEntryUrl)
	{
		application = targetApplication;
	}

	/// <summary>Initializes a new instance of the class with serialized data.</summary>
	/// <param name="info">The serialization information that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The streaming context that contains contextual information about the source or destination.</param>
	protected SsoAuthenticationException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			application = info.GetString("application");
		}
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221266;
	}

	/// <summary>Deserializes the exception object.</summary>
	/// <param name="info">The serialization information that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The streaming context that contains contextual information about the source or destination.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		info?.AddValue("application", application);
	}
}
