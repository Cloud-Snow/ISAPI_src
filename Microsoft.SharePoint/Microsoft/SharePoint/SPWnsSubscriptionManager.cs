using System;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

internal class SPWnsSubscriptionManager : ISPWnsSubscriptionManager
{
	private SPContentDatabase m_db;

	public SPWnsSubscriptionManager(SPContentDatabase contentDatabase)
	{
		m_db = contentDatabase;
	}

	public void DeleteSubscription(Guid siteId, Guid alertId, int userId)
	{
		using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_DeleteSubscription(siteId, alertId, userId);
		m_db.SqlSession.ExecuteNonQuery(sPSqlCommand);
		if (sPSqlCommand.ReturnValue != 0)
		{
			ULS.SendTraceTag(4478688u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.High, "DeleteSubscription failed to delete notification. Return: {0} Site: {1} Alert: {2} UserId: {3}", sPSqlCommand.ReturnValue, siteId, alertId, userId);
		}
	}

	public void SetChannelTimeout(Guid siteId, Guid webId, Guid alertId, string channelTimeout)
	{
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableChannelThrottledUpdates))
		{
			return;
		}
		using SPSite sPSite = new SPSite(siteId);
		using SPWeb sPWeb = sPSite.OpenWeb(webId);
		SPAlertCollection sPAlertCollection = null;
		SPAlert sPAlert = null;
		using (new SPMonitoredScope(false, 0u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Verbose, "GetAlertForChannelTimoutUpdate", true, true, true, null))
		{
			sPAlertCollection = ((!SPFarm.CheckFlag(ServerDebugFlags.DisableSingleAlertIdQuerying)) ? new SPAlertCollection(sPSite, sPWeb, alertId) : sPWeb.Alerts);
			try
			{
				sPAlert = sPAlertCollection[alertId];
			}
			catch (SPException)
			{
				ULS.SendTraceTag(7968393u, ULSCat.msoulscat_WSS_Alerts, ULSTraceLevel.Medium, "SetChannelTimeout - alert could not be found - Site: {0} Alert: {1}", siteId, alertId);
				return;
			}
		}
		if (sPAlert != null)
		{
			sPAlert.Properties["wnsthrottleexpires"] = channelTimeout;
			sPAlert.Update();
		}
	}
}
