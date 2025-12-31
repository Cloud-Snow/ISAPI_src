using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Analytics;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Guid("7BC36078-D891-4627-A948-4BA17E9A74E8")]
[Obsolete("LogImportJobDefinition is no longer supported.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LogImportJobDefinition : SPJobDefinition
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static SPSchedule PreferredSchedule => SPSchedule.FromString("daily between 00:15:00 and 02:15:00");

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string PreferredName => "PortalAnalyticsLogImportJob";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LogImportJobDefinition()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="service"></param>
	public LogImportJobDefinition(SPService service)
		: this(PreferredName, service)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="service"></param>
	public LogImportJobDefinition(string name, SPService service)
		: base(name, service, null, SPJobLockType.None)
	{
	}
}
