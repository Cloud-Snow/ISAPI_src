using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class InvalidItemVariableException : ActivityFeedException
{
	public InvalidItemVariableException()
	{
	}

	public InvalidItemVariableException(string msg)
		: base(msg)
	{
	}

	public InvalidItemVariableException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected InvalidItemVariableException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
