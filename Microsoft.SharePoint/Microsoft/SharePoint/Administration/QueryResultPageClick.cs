using System;
using System.Collections.Generic;

namespace Microsoft.SharePoint.Administration;

internal class QueryResultPageClick : SPSimpleUsageEvent
{
	internal int BlockType;

	internal DateTime ClickTime;

	internal int ClickType;

	internal string PageImpressionId;

	internal int ResultPosition;

	internal int SubResultIndex;

	internal Guid TenantId;

	public QueryResultPageClick(int pBlockType, DateTime pClickTime, int pClickType, string pPageImpressionId, int pResultPosition, int pSubResultIndex, Guid pTenantId)
	{
		BlockType = pBlockType;
		ClickTime = pClickTime;
		ClickType = pClickType;
		PageImpressionId = pPageImpressionId;
		ResultPosition = pResultPosition;
		SubResultIndex = pSubResultIndex;
		TenantId = pTenantId;
	}

	internal QueryResultPageClick()
	{
	}

	public override void WriteLog()
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("BlockType", BlockType);
		dictionary.Add("ClickTime", ClickTime);
		dictionary.Add("ClickType", ClickType);
		dictionary.Add("PageImpressionId", PageImpressionId);
		dictionary.Add("ResultPosition", ResultPosition);
		dictionary.Add("SubResultIndex", SubResultIndex);
		dictionary.Add("TenantId", TenantId);
		SPSimpleUsageEventLog.WriteLog("QueryResultPageClick", dictionary);
	}

	public static void WriteLog(int pBlockType, DateTime pClickTime, int pClickType, string pPageImpressionId, int pResultPosition, int pSubResultIndex, Guid pTenantId)
	{
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("BlockType", pBlockType);
		dictionary.Add("ClickTime", pClickTime);
		dictionary.Add("ClickType", pClickType);
		dictionary.Add("PageImpressionId", pPageImpressionId);
		dictionary.Add("ResultPosition", pResultPosition);
		dictionary.Add("SubResultIndex", pSubResultIndex);
		dictionary.Add("TenantId", pTenantId);
		SPSimpleUsageEventLog.WriteLog("QueryResultPageClick", dictionary);
	}
}
