using System;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.Preservation;

internal class PreservationWebEventReceiver : SPWebEventReceiver
{
	internal const string ReceiverName = "PreservationWebEventReceiver";

	public override void WebDeleting(SPWebEventProperties properties)
	{
		base.WebDeleting(properties);
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("PreservationWebEventReceiver");
		monitoredScopeWrapper.RunWithMonitoredScope(delegate
		{
			if (!Utility.IsInContentDeploymentContext())
			{
				HoldSettings holdSettings = new HoldSettings(properties.Web.Site);
				if (holdSettings.IsAnyParentOnHold(properties.ServerRelativeUrl))
				{
					properties.Status = SPEventReceiverStatus.CancelWithError;
					properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationDeleteWebErrorMsg);
				}
			}
		});
	}

	public override void WebMoving(SPWebEventProperties properties)
	{
		base.WebMoving(properties);
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("PreservationWebEventReceiver");
		monitoredScopeWrapper.RunWithMonitoredScope(delegate
		{
			HoldSettings holdSettings = new HoldSettings(properties.Web.Site);
			if ((holdSettings.IsOnHold(properties.ServerRelativeUrl) || holdSettings.IsAnySubwebOnHold(properties.ServerRelativeUrl)) && !string.Equals(properties.ServerRelativeUrl, properties.NewServerRelativeUrl, StringComparison.OrdinalIgnoreCase))
			{
				properties.Status = SPEventReceiverStatus.CancelWithError;
				properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationMoveSiteErrorMsg);
			}
		});
	}

	public override void SiteDeleting(SPWebEventProperties properties)
	{
		base.SiteDeleting(properties);
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("PreservationWebEventReceiver");
		monitoredScopeWrapper.RunWithMonitoredScope(delegate
		{
			if (!Utility.IsInContentDeploymentContext())
			{
				HoldSettings holdSettings = new HoldSettings(properties.Web.Site);
				if (holdSettings.IsAnySubwebOnHold(properties.ServerRelativeUrl))
				{
					properties.Status = SPEventReceiverStatus.CancelWithError;
					properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationDeleteSiteErrorMsg);
				}
			}
		});
	}
}
