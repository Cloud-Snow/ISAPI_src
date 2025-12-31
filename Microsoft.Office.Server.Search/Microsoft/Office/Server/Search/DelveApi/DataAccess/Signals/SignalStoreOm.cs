using System;
using System.Collections.Generic;
using System.Threading.Tasks;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Analytics;
using Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.Signals;

internal class SignalStoreOm : Microsoft.Office.Server.Search.DelveApi.DataAccess.Signals.ISignalStore
{
	private readonly SearchServiceApplicationProxy ssaProxy;

	private readonly Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext;

	public SignalStoreOm(Microsoft.Office.Server.Search.DelveApi.DataAccess.IDelveApiContext apiContext)
	{
		this.apiContext = apiContext;
		ssaProxy = GetSearchServiceApplicationProxy();
	}

	public Task<bool> PostSignalsAsync(Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal[] signals)
	{
		List<AnalyticsSignal> list = new List<AnalyticsSignal>();
		string userId = GetUserId();
		Guid tenantId = GetTenantId();
		foreach (Microsoft.Office.Server.Search.DelveApi.DataAccess.SharePoint.Signals.Model.Signal signal in signals)
		{
			AnalyticsSignal analyticsSignal = new AnalyticsSignal();
			analyticsSignal.Actor = new AnalyticsActor
			{
				Id = ((signal.SignalActor != null) ? (signal.SignalActor.Id ?? userId) : userId),
				TenantId = tenantId
			};
			if (signal.SignalItem != null)
			{
				AnalyticsItem analyticsItem = new AnalyticsItem();
				analyticsItem.Id = signal.SignalItem.Id ?? "0";
				AnalyticsItem analyticsItem2 = analyticsItem;
				if (signal.SignalItem.PropertyBag != null)
				{
					analyticsItem2.Properties = (Dictionary<string, string>)signal.SignalItem.PropertyBag;
				}
				analyticsSignal.Item = analyticsItem2;
			}
			if (signal.SignalAction != null)
			{
				AnalyticsAction analyticsAction = new AnalyticsAction();
				analyticsAction.ActionType = signal.SignalAction.ActionType;
				analyticsAction.UserTime = signal.SignalAction.UserTime;
				analyticsAction.ExpireTime = signal.SignalAction.Expires;
				AnalyticsAction analyticsAction2 = analyticsAction;
				if (signal.SignalAction.PropertyBag != null)
				{
					analyticsAction2.Properties = (Dictionary<string, string>)signal.SignalAction.PropertyBag;
				}
				analyticsSignal.Action = analyticsAction2;
			}
			analyticsSignal.Source = signal.Source;
			list.Add(analyticsSignal);
		}
		ULS.SendTraceTag(7907276u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Medium, "Sending {0} signals", list.Count);
		ssaProxy.SendAnalyticsSignals(list);
		return Task.FromResult(result: true);
	}

	private Guid GetTenantId()
	{
		SPContext sPContext = ((Microsoft.Office.Server.Search.DelveApi.DataAccess.DelveApiContext)apiContext).SPContext;
		if (sPContext == null)
		{
			ULS.SendTraceTag(8938124u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "SignalStoreOm.GetTenantId: spContext is null.");
			return Guid.Empty;
		}
		SPSiteSubscription siteSubscription = sPContext.SiteSubscription;
		if (siteSubscription == null)
		{
			return Guid.Empty;
		}
		return siteSubscription.Id;
	}

	private string GetUserId()
	{
		string currentThreadUserLogin = SignalApi.GetCurrentThreadUserLogin();
		if (currentThreadUserLogin == null)
		{
			ULS.SendTraceTag(8938125u, ULSCat.msoulscat_SEARCH_DelveMiddleTier, ULSTraceLevel.Verbose, "SignalStoreOm.GetUserId: userId is null.");
		}
		return currentThreadUserLogin;
	}

	private SearchServiceApplicationProxy GetSearchServiceApplicationProxy()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (current == null)
		{
			throw new InvalidOperationException("SPServiceContext is null");
		}
		return SearchServiceApplicationProxy.GetProxy(current) as SearchServiceApplicationProxy;
	}
}
