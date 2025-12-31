using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class NotFoundActivityTypeException : ActivityFeedException
{
	public NotFoundActivityTypeException()
	{
	}

	public NotFoundActivityTypeException(string msg)
		: base(msg)
	{
	}

	public NotFoundActivityTypeException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected NotFoundActivityTypeException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
