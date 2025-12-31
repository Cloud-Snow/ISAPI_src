using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

public class SPSimpleUsageEvent
{
	internal static readonly HashSet<string> OnPremEvents = new HashSet<string> { "UserEngagement", "RUMUsage", "SPUnifiedAuditEntry" };

	public virtual void WriteLog()
	{
	}
}
