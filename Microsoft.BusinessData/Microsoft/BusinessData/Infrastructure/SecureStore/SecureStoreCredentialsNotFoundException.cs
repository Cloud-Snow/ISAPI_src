using System;
using System.Runtime.Serialization;
using System.Security.Permissions;

namespace Microsoft.BusinessData.Infrastructure.SecureStore;

/// <summary>Represents an exception that is thrown from the SecureStore when the credentials are not available for a given target application.</summary>
[Serializable]
public class SecureStoreCredentialsNotFoundException : SecureStoreException
{
	private string targetApplicationId;

	private Uri credentialManagementUrl;

	/// <summary>Gets the credential management URL if the application type is an individual application.</summary>
	/// <returns>Returns <see cref="T:System.Uri" />.The credential management URL.</returns>
	public Uri CredentialManagementUrl => credentialManagementUrl;

	/// <summary>Gets the target application identifier for which the credentials are not available.</summary>
	/// <returns>Returns <see cref="T:System.String" />.The target application identifier.</returns>
	public string TargetApplicationId => targetApplicationId;

	/// <summary>Constructs a new instance of the class.</summary>
	public SecureStoreCredentialsNotFoundException()
	{
	}

	/// <summary>Constructs a new instance of the class with a message.</summary>
	/// <param name="message">The message string.</param>
	public SecureStoreCredentialsNotFoundException(string message)
		: base(message)
	{
	}

	/// <summary>Constructs a new instance of the class with a message and an inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="innerException">The inner exception object.</param>
	public SecureStoreCredentialsNotFoundException(string message, Exception innerException)
		: base(message, innerException)
	{
	}

	/// <summary>Constructs a new instance of the class with a message and application information.</summary>
	/// <param name="message">The message text.</param>
	/// <param name="targetAppId">The target application identifier.</param>
	/// <param name="url">The credential management URL.</param>
	public SecureStoreCredentialsNotFoundException(string message, string targetAppId, Uri url)
		: base(message)
	{
		if (targetAppId == null)
		{
			throw new ArgumentNullException("targetAppId");
		}
		targetApplicationId = targetAppId;
		credentialManagementUrl = url;
	}

	/// <summary>Constructs a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	protected SecureStoreCredentialsNotFoundException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			targetApplicationId = info.GetString("targetApplicationId");
			credentialManagementUrl = (Uri)info.GetValue("credentialManagementUrl", typeof(Uri));
		}
	}

	/// <summary>Sets the Serializationinfo object with information about the exception.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		if (info != null)
		{
			info.AddValue("targetApplicationId", targetApplicationId);
			info.AddValue("credentialManagementUrl", credentialManagementUrl);
		}
	}
}
