using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;
using Microsoft.Office.Server.Search.DelveApi.DataModel;
using Microsoft.Office.Server.Search.DelveApi.REST;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals;

internal sealed class SignalConverter
{
	private string clientType;

	public SignalConverter(string clientType)
	{
		this.clientType = clientType;
	}

	public Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal ConvertToSignalStoreSignal(RequestSignal requestSignal)
	{
		return requestSignal.Type switch
		{
			RequestSignalType.Clicked => ConvertToClickedSignal(requestSignal), 
			RequestSignalType.Elevated => ConvertToElevatedSignal(requestSignal), 
			RequestSignalType.FeedConsumed => ConvertToFeedConsumedSignal(requestSignal), 
			RequestSignalType.ProfileViewed => ConvertToViralNotificationSignal(requestSignal), 
			RequestSignalType.Shown => ConvertToShownSignal(requestSignal), 
			RequestSignalType.Tag => ConvertToTagSignal(requestSignal), 
			RequestSignalType.Untag => ConvertToTagSignal(requestSignal), 
			RequestSignalType.Follow => ConvertToFollowSignal(requestSignal), 
			RequestSignalType.UnFollow => ConvertToFollowSignal(requestSignal), 
			_ => throw new Microsoft.Office.Server.Search.DelveApi.MiddleTierBadRequestException(Microsoft.Office.Server.Search.DelveApi.REST.DelveApiErrorCode.SignalStorePostFailedInvalidParameter, "Unknown signal type {0}.", requestSignal.Type), 
		};
	}

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal ConvertToElevatedSignal(RequestSignal requestSignal)
	{
		DateTime utcNow = DateTime.UtcNow;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal();
		signal.SignalAction = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalAction("Elevate");
		signal.SignalAction.UserTime = utcNow;
		signal.SignalAction.PropertyBag.Add("Context", requestSignal.Context);
		signal.SignalItem = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalItem(requestSignal.UserEmail);
		signal.SignalActor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalActor(null);
		signal.Source = clientType;
		return signal;
	}

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal ConvertToShownSignal(RequestSignal requestSignal)
	{
		DateTime utcNow = DateTime.UtcNow;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal();
		signal.SignalAction = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalAction("Shown");
		signal.SignalAction.UserTime = utcNow;
		signal.SignalAction.PropertyBag.Add("clientType", clientType);
		signal.SignalAction.PropertyBag.Add("sourcePage", requestSignal.SourcePage);
		signal.SignalAction.PropertyBag.Add("queryText", requestSignal.QueryText);
		signal.SignalItem = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalItem(requestSignal.ImpressionId);
		foreach (KeyValuePair<string, string> item in requestSignal.Items)
		{
			signal.SignalItem.PropertyBag.Add(item.Key, item.Value);
		}
		signal.SignalActor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalActor(null);
		signal.Source = clientType;
		return signal;
	}

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal ConvertToTagSignal(RequestSignal requestSignal)
	{
		DateTime utcNow = DateTime.UtcNow;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal();
		signal.SignalAction = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalAction("Tag")
		{
			UserTime = utcNow
		};
		signal.SignalActor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalActor(requestSignal.ActorId);
		signal.SignalItem = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalItem(requestSignal.DocumentUrl);
		signal.Source = clientType;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal2 = signal;
		signal2.SignalAction.PropertyBag.Add("TagAction", (requestSignal.Type == RequestSignalType.Tag) ? "Add" : "Remove");
		signal2.SignalAction.PropertyBag.Add("TagName", requestSignal.TagName);
		return signal2;
	}

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal ConvertToFollowSignal(RequestSignal requestSignal)
	{
		DateTime utcNow = DateTime.UtcNow;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal();
		signal.SignalAction = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalAction("Follow")
		{
			UserTime = utcNow
		};
		signal.SignalActor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalActor(requestSignal.ActorId);
		signal.SignalItem = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalItem(requestSignal.TagName ?? requestSignal.DocumentUrl);
		signal.Source = clientType;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal2 = signal;
		signal2.SignalAction.PropertyBag.Add("ActionVerb", (requestSignal.Type == RequestSignalType.Follow) ? "Follow" : "UnFollow");
		return signal2;
	}

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal ConvertToClickedSignal(RequestSignal requestSignal)
	{
		DateTime utcNow = DateTime.UtcNow;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal();
		signal.SignalAction = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalAction("Clicked");
		signal.SignalAction.UserTime = utcNow;
		signal.SignalAction.PropertyBag.Add("clientType", clientType);
		signal.SignalAction.PropertyBag.Add("sourcePage", requestSignal.SourcePage);
		signal.SignalAction.PropertyBag.Add("clickRank", requestSignal.DocumentPosition);
		signal.SignalAction.PropertyBag.Add("itemId", requestSignal.DocumentId);
		signal.SignalAction.PropertyBag.Add("clickType", requestSignal.ClickType);
		signal.SignalItem = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalItem(requestSignal.DocumentUrl);
		signal.SignalItem.PropertyBag.Add("piPageImpression", requestSignal.ImpressionId);
		signal.SignalActor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalActor(null);
		signal.Source = clientType;
		return signal;
	}

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal ConvertToFeedConsumedSignal(RequestSignal requestSignal)
	{
		int num = 0;
		DateTime utcNow = DateTime.UtcNow;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal();
		signal.SignalAction = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalAction("ForFeedConsumed");
		signal.SignalAction.UserTime = utcNow;
		signal.SignalAction.PropertyBag.Add("LastPositionSeen", num.ToString(CultureInfo.InvariantCulture));
		signal.SignalItem = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalItem("null");
		signal.SignalActor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalActor(null);
		signal.Source = clientType;
		return signal;
	}

	internal Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal ConvertToViralNotificationSignal(RequestSignal requestSignal)
	{
		DateTime utcNow = DateTime.UtcNow;
		Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal();
		signal.SignalAction = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalAction("ViralNotification");
		signal.SignalAction.UserTime = utcNow;
		signal.SignalItem = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalItem(requestSignal.UserEmail);
		signal.SignalActor = new Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.SignalActor(null);
		signal.Source = clientType;
		return signal;
	}
}
