using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class TenantOfficeGraphSwitch : SPSimpleUsageEvent
{
	internal Guid TenantId;

	internal bool Enabled;

	public TenantOfficeGraphSwitch(Guid pTenantId, bool pEnabled)
	{
		TenantId = pTenantId;
		Enabled = pEnabled;
	}

	internal TenantOfficeGraphSwitch()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("TenantId", TenantId);
		dictionary.Add("Enabled", Enabled);
		SPSimpleUsageEventLog.WriteLog("TenantOfficeGraphSwitch", dictionary);
	}

	public static void WriteLog(Guid pTenantId, bool pEnabled)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("TenantId", pTenantId);
		dictionary.Add("Enabled", pEnabled);
		SPSimpleUsageEventLog.WriteLog("TenantOfficeGraphSwitch", dictionary);
	}
}
