using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Analytics;

[ScriptType("Microsoft.SharePoint.Client.Search.Analytics.UsageAnalytics", ServerTypeId = "{1b61778a-cec2-49bf-b9cc-1264b133307f}")]
public sealed class UsageAnalytics : ClientObject
{
	public UsageAnalytics(ClientRuntimeContext context, Site site)
		: this(context, new ObjectPathConstructor(context, "{1b61778a-cec2-49bf-b9cc-1264b133307f}", new object[1] { site }))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public UsageAnalytics(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public AnalyticsItemData GetAnalyticsItemData(int eventType, ListItem listItem)
	{
		ClientRuntimeContext context = base.Context;
		return new AnalyticsItemData(context, new ObjectPathMethod(context, base.Path, "GetAnalyticsItemData", new object[2] { eventType, listItem }));
	}

	[Remote]
	public AnalyticsItemData GetAnalyticsItemDataForApplicationEventType(Guid appEventType, ListItem listItem)
	{
		ClientRuntimeContext context = base.Context;
		return new AnalyticsItemData(context, new ObjectPathMethod(context, base.Path, "GetAnalyticsItemDataForApplicationEventType", new object[2] { appEventType, listItem }));
	}

	[Remote]
	public void DeleteStandardEventUsageData(int eventType)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteStandardEventUsageData", new object[1] { eventType });
		context.AddQuery(query);
	}

	[Remote]
	public void DeleteCustomEventUsageData(Guid appEventTypeId)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteCustomEventUsageData", new object[1] { appEventTypeId });
		context.AddQuery(query);
	}
}
