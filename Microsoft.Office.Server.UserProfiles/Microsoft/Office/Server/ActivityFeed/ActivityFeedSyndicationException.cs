using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityFeedSyndicationException : ActivityFeedException
{
	public ActivityFeedSyndicationException()
	{
	}

	public ActivityFeedSyndicationException(string msg)
		: base(msg)
	{
	}

	public ActivityFeedSyndicationException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected ActivityFeedSyndicationException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
