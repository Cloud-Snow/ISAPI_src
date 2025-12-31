using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the exception that is thrown when the number of search patterns passed as parameters to the Search or SearchAudiences method in <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileSearchManager" /> exceeds 10.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TooManySearchTermException : UserProfileException
{
	public TooManySearchTermException()
	{
	}

	/// <param name="msg"></param>
	public TooManySearchTermException(string msg)
		: base(msg)
	{
	}

	/// <param name="msg"></param>
	/// <param name="e"></param>
	public TooManySearchTermException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <param name="i"></param>
	/// <param name="c"></param>
	protected TooManySearchTermException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
