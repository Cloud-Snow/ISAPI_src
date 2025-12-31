using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class InvalidFeedSchemaMappingException : Exception
{
	public InvalidFeedSchemaMappingException()
		: this("Invalid Feed Schema Mapping.")
	{
	}

	public InvalidFeedSchemaMappingException(string msg)
		: this(msg, null)
	{
	}

	public InvalidFeedSchemaMappingException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected InvalidFeedSchemaMappingException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
