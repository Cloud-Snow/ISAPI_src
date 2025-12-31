using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Analytics;

[ScriptType("SP.Analytics.AnalyticsUsageEntry", ServerTypeId = "{47228df5-e073-47ca-97a8-a0537b77a1df}")]
public sealed class AnalyticsUsageEntry : ClientObject
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public AnalyticsUsageEntry(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	[Remote]
	public static void LogAnalyticsEvent(ClientRuntimeContext context, int eventTypeId, string itemId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{47228df5-e073-47ca-97a8-a0537b77a1df}", "LogAnalyticsEvent", new object[2] { eventTypeId, itemId });
		context.AddQuery(query);
	}

	[Remote]
	public static void LogAnalyticsEvent2(ClientRuntimeContext context, int eventTypeId, string itemId, Guid rollupScopeId, Guid siteId, string userId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{47228df5-e073-47ca-97a8-a0537b77a1df}", "LogAnalyticsEvent2", new object[5] { eventTypeId, itemId, rollupScopeId, siteId, userId });
		context.AddQuery(query);
	}

	[Remote]
	public static void LogAnalyticsAppEvent(ClientRuntimeContext context, Guid appEventTypeId, string itemId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{47228df5-e073-47ca-97a8-a0537b77a1df}", "LogAnalyticsAppEvent", new object[2] { appEventTypeId, itemId });
		context.AddQuery(query);
	}

	[Remote]
	public static void LogAnalyticsAppEvent2(ClientRuntimeContext context, Guid appEventTypeId, string itemId, Guid rollupScopeId, Guid siteId, string userId)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ClientAction query = new ClientActionInvokeStaticMethod(context, "{47228df5-e073-47ca-97a8-a0537b77a1df}", "LogAnalyticsAppEvent2", new object[5] { appEventTypeId, itemId, rollupScopeId, siteId, userId });
		context.AddQuery(query);
	}
}
