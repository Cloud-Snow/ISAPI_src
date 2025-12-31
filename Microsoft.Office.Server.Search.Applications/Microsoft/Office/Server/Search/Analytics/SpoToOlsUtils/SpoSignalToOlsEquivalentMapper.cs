using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.Analytics.SpoToOlsUtils;

internal static class SpoSignalToOlsEquivalentMapper
{
	internal const string ClickActionEntitySet = "ClickActions";

	internal const string FollowActionEntitySet = "FollowActions";

	internal const string DisplayActionEntitySet = "DisplayActions";

	internal const string ModifyActionEntitySet = "ModifyActions";

	internal const string TagActionEntitySet = "TagActions";

	internal const string AccessActionEntitySet = "AccessActions";

	internal const string ActorIdPropertyName = "ActorId";

	internal const string ResourceIdPropertyName = "ResourceId";

	internal const string ResourceTitlePropertyName = "ResourceTitle";

	internal const string AppUsedPropertyName = "AppUsed";

	internal const string DeviceTypePropertyName = "DeviceType";

	internal const string ClientTimestampPropertyName = "ClientTimestamp";

	internal const string ServerTimestampPropertyName = "ServerTimestamp";

	internal const string IsUndoPropertyName = "IsUndo";

	internal const string ResourceTypePropertyName = "ResourceType";

	internal const string ClickTypePropertyName = "ClickType";

	internal const string DisplayActionIdPropertyName = "DisplayActionId";

	internal const string SourcePagePropertyName = "SourcePage";

	internal const string TagNamePropertyName = "TagName";

	internal const string QueryTextPropertyName = "QueryText";

	internal const string ResultsPropertyName = "Results";

	internal const string SignalClientTypePropertyName = "clientType";

	internal const string SignalClickTypePropertyName = "clickType";

	internal const string SignalContextPropertyName = "Context";

	internal const string SignalQueryTextPropertyName = "queryText";

	internal const string SignalResultsPropertyName = "results";

	internal const string SignalTagNamePropertyName = "TagName";

	internal const string SignalSourcePagePropertyName = "sourcePage";

	internal const string SignalTagActionPropertyName = "TagAction";

	internal const string SignalActionVerbPropertyName = "ActionVerb";

	internal const string SignalPiPageImpressionPropertyName = "piPageImpression";

	internal const string SignalSourcePropertyName = "Source";

	private static readonly Dictionary<string, Func<AnalyticsSignal, Dictionary<string, object>, string>> SignalsToActionNodes = new Dictionary<string, Func<AnalyticsSignal, Dictionary<string, object>, string>>
	{
		{ "Clicked", ClickActionMapping },
		{ "Elevate", ElevatActionMapping },
		{ "Follow", FollowActionMapping },
		{ "ForFeedConsumed", ForFeedConsumedActionMapping },
		{ "Modified", ModifiedActionMapping },
		{ "Shown", ShownActionMapping },
		{ "Tag", TagActionMapping },
		{ "Viewed", ViewedActionMapping },
		{ "ViewedVideo", ViewedVideoActionMapping },
		{ "ViralNotification", ViralNotificationActionMapping }
	};

	private static readonly Dictionary<string, string> SignalSourceTypeMapping = new Dictionary<string, string>
	{
		{ "501", "Delve" },
		{ "601", "SharePoint" },
		{ "701", "SharePoint" }
	};

	private static string GetSignalActionProperty(AnalyticsSignal signal, string actionPropertyName)
	{
		if (signal.Action.Properties == null)
		{
			return string.Empty;
		}
		signal.Action.Properties.TryGetValue(actionPropertyName, out var value);
		return value;
	}

	private static string GetSignalItemProperty(AnalyticsSignal signal, string itemPropertyName)
	{
		if (signal.Item == null || signal.Item.Properties == null)
		{
			return string.Empty;
		}
		signal.Item.Properties.TryGetValue(itemPropertyName, out var value);
		return value;
	}

	internal static string MapToKnownSourceType(string signalSource)
	{
		if (signalSource == null)
		{
			return string.Empty;
		}
		if (!SignalSourceTypeMapping.ContainsKey(signalSource))
		{
			return signalSource;
		}
		return SignalSourceTypeMapping[signalSource];
	}

	internal static IDictionary<string, object> ConvertSignalToActionNodeData(AnalyticsSignal signal, out string entitySet)
	{
		if (signal == null || signal.Action == null || signal.Action.ActionType == null || signal.Actor == null || signal.Actor.Id == null || !SignalsToActionNodes.ContainsKey(signal.Action.ActionType))
		{
			entitySet = null;
			return null;
		}
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("ActorId", signal.Actor.Id);
		dictionary.Add("AppUsed", signal.Source);
		dictionary.Add("ClientTimestamp", (DateTimeOffset)signal.Action.UserTime);
		dictionary.Add("IsUndo", false);
		dictionary.Add("ResourceTitle", string.Empty);
		dictionary.Add("ResourceType", string.Empty);
		dictionary.Add("DeviceType", string.Empty);
		dictionary.Add("ResourceId", (signal.Item == null || signal.Item.Id == null) ? string.Empty : signal.Item.Id);
		Dictionary<string, object> dictionary2 = dictionary;
		entitySet = SignalsToActionNodes[signal.Action.ActionType](signal, dictionary2);
		return dictionary2;
	}

	private static string ClickActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		oDataProperties["AppUsed"] = GetSignalActionProperty(signal, "clientType");
		oDataProperties["ClickType"] = GetSignalActionProperty(signal, "clickType");
		oDataProperties["DisplayActionId"] = GetSignalItemProperty(signal, "piPageImpression");
		oDataProperties["SourcePage"] = GetSignalActionProperty(signal, "sourcePage");
		return "ClickActions";
	}

	private static string ElevatActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		oDataProperties["ClickType"] = "personElevate";
		oDataProperties["DisplayActionId"] = string.Empty;
		oDataProperties["SourcePage"] = GetSignalActionProperty(signal, "Context");
		return "ClickActions";
	}

	private static string FollowActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		string signalActionProperty = GetSignalActionProperty(signal, "ActionVerb");
		oDataProperties["IsUndo"] = signalActionProperty.Equals("Unfollow");
		oDataProperties["ResourceType"] = (signal.Item.Id.StartsWith("TAG", StringComparison.CurrentCultureIgnoreCase) ? "board" : null);
		return "FollowActions";
	}

	private static string ForFeedConsumedActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		oDataProperties["ResourceType"] = "feed";
		oDataProperties["AppUsed"] = MapToKnownSourceType(signal.Source);
		oDataProperties["QueryText"] = GetSignalActionProperty(signal, "queryText");
		oDataProperties["Results"] = GetSignalItemProperty(signal, "results");
		oDataProperties["SourcePage"] = "Home";
		return "DisplayActions";
	}

	private static string ModifiedActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		oDataProperties["AppUsed"] = MapToKnownSourceType(signal.Source);
		oDataProperties["ServerTimestamp"] = (DateTimeOffset)signal.Action.ExpireTime;
		return "ModifyActions";
	}

	private static string ShownActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		oDataProperties["AppUsed"] = GetSignalActionProperty(signal, "clientType");
		oDataProperties["QueryText"] = GetSignalActionProperty(signal, "queryText");
		oDataProperties["Results"] = GetSignalItemProperty(signal, "results");
		oDataProperties["SourcePage"] = GetSignalActionProperty(signal, "sourcePage");
		return "DisplayActions";
	}

	private static string TagActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		string signalActionProperty = GetSignalActionProperty(signal, "TagAction");
		oDataProperties["AppUsed"] = MapToKnownSourceType(signal.Source);
		oDataProperties["IsUndo"] = signalActionProperty.Equals("Remove");
		oDataProperties["TagName"] = GetSignalActionProperty(signal, "TagName");
		return "TagActions";
	}

	private static string ViewedActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		oDataProperties["ActorId"] = string.Join("|", signal.Actor.Id, signal.Actor.TenantId);
		oDataProperties["AppUsed"] = MapToKnownSourceType(signal.Source);
		oDataProperties["ServerTimestamp"] = signal.Action.ExpireTime;
		return "AccessActions";
	}

	private static string ViewedVideoActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		oDataProperties["AppUsed"] = MapToKnownSourceType(signal.Source);
		oDataProperties["ResourceType"] = "video";
		oDataProperties["ServerTimestamp"] = signal.Action.ExpireTime;
		return "AccessActions";
	}

	private static string ViralNotificationActionMapping(AnalyticsSignal signal, IDictionary<string, object> oDataProperties)
	{
		oDataProperties["AppUsed"] = MapToKnownSourceType(signal.Source);
		oDataProperties["ResourceType"] = "person";
		return "AccessActions";
	}
}
