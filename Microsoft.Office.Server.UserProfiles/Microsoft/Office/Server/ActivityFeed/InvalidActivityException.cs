using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class InvalidActivityException : ActivityFeedException
{
	public InvalidActivityException()
	{
	}

	public InvalidActivityException(string msg)
		: base(msg)
	{
	}

	public InvalidActivityException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected InvalidActivityException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
