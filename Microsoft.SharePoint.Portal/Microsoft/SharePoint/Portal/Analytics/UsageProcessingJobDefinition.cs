using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Analytics;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Guid("0E6FDD64-91E3-4972-A1B8-34552269F839")]
[Obsolete("UsageProcessingJobDefinition is no longer supported.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UsageProcessingJobDefinition : SPJobDefinition
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static SPSchedule PreferredSchedule => SPSchedule.FromString("every 15 minutes between 0 and 59");

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public static string PreferredName => "PortalAnalyticsDataProcessingJob";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public UsageProcessingJobDefinition()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="portalService"></param>
	public UsageProcessingJobDefinition(SPService portalService)
		: this(PreferredName, portalService)
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="portalService"></param>
	public UsageProcessingJobDefinition(string name, SPService portalService)
		: base(name, portalService, null, SPJobLockType.None)
	{
	}
}
