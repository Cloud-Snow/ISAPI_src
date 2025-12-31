using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityFeedLimitOverflowException : ActivityFeedException
{
	public ActivityFeedLimitOverflowException()
	{
	}

	public ActivityFeedLimitOverflowException(string msg)
		: base(msg)
	{
	}

	public ActivityFeedLimitOverflowException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected ActivityFeedLimitOverflowException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
