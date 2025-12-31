using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when a user requests changes since a particular point in time, but that point in time is older than the earliest change on record.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ChangeTokenTooEarlyException : UserProfileException
{
	private long m_firstValidChangeNumber;

	internal long FirstValidChangeNumber => m_firstValidChangeNumber;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.ChangeTokenTooEarlyException" /> class.</summary>
	public ChangeTokenTooEarlyException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.ChangeTokenTooEarlyException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public ChangeTokenTooEarlyException(string msg)
		: base(msg)
	{
	}

	public ChangeTokenTooEarlyException(long firstValidChangeNumber, string msg)
		: base(msg)
	{
		m_firstValidChangeNumber = firstValidChangeNumber;
	}

	public ChangeTokenTooEarlyException(long firstValidChangeNumber, string msg, Exception e)
		: base(msg, e)
	{
		m_firstValidChangeNumber = firstValidChangeNumber;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.ChangeTokenTooEarlyException" /> class.</summary>
	/// <param name="i">The SerializationInfo object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="c">The StreamingContext object that contains contextual information about the source or destination.</param>
	protected ChangeTokenTooEarlyException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
