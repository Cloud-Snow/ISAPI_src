using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityFeedPermissionDeniedException : ActivityFeedException
{
	public ActivityFeedPermissionDeniedException()
	{
	}

	public ActivityFeedPermissionDeniedException(string msg)
		: base(msg)
	{
	}

	public ActivityFeedPermissionDeniedException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected ActivityFeedPermissionDeniedException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
