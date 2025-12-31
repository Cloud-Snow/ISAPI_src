using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when an attempt to create a personal site fails.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PersonalSiteCreateException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateException" /> class. </summary>
	public PersonalSiteCreateException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public PersonalSiteCreateException(string msg)
		: base(msg)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public PersonalSiteCreateException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateException" /> class.</summary>
	/// <param name="i">Data needed to serialize or deserialize an object.</param>
	/// <param name="c">Source and destination of a given serialized stream, which provides an additional caller-defined context.</param>
	protected PersonalSiteCreateException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
