using System;
using Microsoft.SharePoint.Client.Search.Analytics;

namespace Microsoft.SharePoint.Client.Search.Applications;

public class ScriptTypeFactory : IScriptTypeFactory
{
	public IFromJson CreateObjectFromScriptType(string scriptType, ClientRuntimeContext context)
	{
		if (scriptType == null)
		{
			throw new ArgumentNullException("scriptType");
		}
		return scriptType switch
		{
			"Microsoft.SharePoint.Client.Search.Analytics.AnalyticsItemData" => new AnalyticsItemData(context, null), 
			"Microsoft.SharePoint.Client.Search.Analytics.UsageAnalytics" => new UsageAnalytics(context, (ObjectPath)null), 
			_ => null, 
		};
	}
}
