using System;
using System.Reflection;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ActivityFeedException : Exception
{
	public ActivityFeedException()
		: this("Error in ActivityFeed internal execution.")
	{
	}

	public ActivityFeedException(string msg)
		: this(msg, null)
	{
	}

	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public ActivityFeedException(string msg, Exception e)
		: base(msg, e)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}

	protected ActivityFeedException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
