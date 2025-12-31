using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class RemotePersonalSiteHostException : UserProfileException
{
	public RemotePersonalSiteHostException()
	{
	}

	public RemotePersonalSiteHostException(string msg)
		: base(msg)
	{
	}

	public RemotePersonalSiteHostException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected RemotePersonalSiteHostException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
