using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class InvalidCreateOperationException : ActivityFeedException
{
	public InvalidCreateOperationException()
	{
	}

	public InvalidCreateOperationException(string msg)
		: base(msg)
	{
	}

	public InvalidCreateOperationException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected InvalidCreateOperationException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
