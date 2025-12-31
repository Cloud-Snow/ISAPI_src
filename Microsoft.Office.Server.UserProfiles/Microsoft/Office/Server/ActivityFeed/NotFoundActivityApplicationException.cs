using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NotFoundActivityApplicationException : ActivityFeedException
{
	public NotFoundActivityApplicationException()
	{
	}

	public NotFoundActivityApplicationException(string msg)
		: base(msg)
	{
	}

	public NotFoundActivityApplicationException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected NotFoundActivityApplicationException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
