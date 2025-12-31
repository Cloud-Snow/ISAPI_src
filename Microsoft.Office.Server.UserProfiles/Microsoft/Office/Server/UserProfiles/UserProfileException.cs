using System;
using System.Reflection;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when a user attempts to instantiate a <see cref="F:Microsoft.Office.Server.UserProfiles.ObjectTypes.UserProfile" /> object, and the creation fails. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserProfileException : Exception
{
	internal Microsoft.Office.Server.UserProfiles.UserProfileError ProfileError { get; private set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileException" /> class.</summary>
	public UserProfileException()
		: this("Exception is thrown from user profile internal execution!")
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public UserProfileException(string msg)
		: this(msg, null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public UserProfileException(string msg, Exception e)
		: base(msg, e)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileException" /> class.</summary>
	/// <param name="i">Data needed to serialize or deserialize an object.</param>
	/// <param name="c">Source and destination of a given serialized stream, which provides an additional caller-defined context.</param>
	protected UserProfileException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}

	internal UserProfileException(Microsoft.Office.Server.UserProfiles.UserProfileError error)
		: base((error != null) ? error.ToString() : null)
	{
		if (error == null)
		{
			throw new ArgumentNullException("error");
		}
		ProfileError = error;
	}

	internal UserProfileException(Microsoft.Office.Server.UserProfiles.UserProfileError error, Exception innerException)
		: base((error != null) ? error.ToString() : null, innerException)
	{
		if (error == null)
		{
			throw new ArgumentNullException("error");
		}
		ProfileError = error;
	}
}
