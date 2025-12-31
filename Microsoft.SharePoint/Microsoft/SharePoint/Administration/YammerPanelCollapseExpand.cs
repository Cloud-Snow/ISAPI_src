using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class YammerPanelCollapseExpand : SPSimpleUsageEvent
{
	internal bool Collapsed;

	public YammerPanelCollapseExpand(bool pCollapsed)
	{
		Collapsed = pCollapsed;
	}

	internal YammerPanelCollapseExpand()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Collapsed", Collapsed);
		SPSimpleUsageEventLog.WriteLog("YammerPanelCollapseExpand", dictionary);
	}

	public static void WriteLog(bool pCollapsed)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("Collapsed", pCollapsed);
		SPSimpleUsageEventLog.WriteLog("YammerPanelCollapseExpand", dictionary);
	}
}
