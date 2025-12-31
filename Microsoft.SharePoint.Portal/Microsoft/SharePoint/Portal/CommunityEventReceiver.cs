using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class CommunityEventReceiver : SPItemEventReceiver
{
	public override void ItemAdding(SPItemEventProperties properties)
	{
		ULS.SendTraceTag(139286u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemAdding: begin");
		HandlePreEvent(properties);
		ULS.SendTraceTag(139287u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemAdding: end");
	}

	public override void ItemUpdating(SPItemEventProperties properties)
	{
		ULS.SendTraceTag(139288u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemDeleting: begin");
		HandlePreEvent(properties);
		ULS.SendTraceTag(139289u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemDeleting: end");
	}

	public override void ItemDeleting(SPItemEventProperties properties)
	{
		ULS.SendTraceTag(139290u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemDeleting: begin");
		HandlePreEvent(properties);
		ULS.SendTraceTag(139291u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemDeleting: end");
	}

	public override void ItemAdded(SPItemEventProperties properties)
	{
		ULS.SendTraceTag(139292u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemAdded: begin");
		HandleEvent(properties);
		ULS.SendTraceTag(139293u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemAdded: end");
	}

	public override void ItemUpdated(SPItemEventProperties properties)
	{
		ULS.SendTraceTag(139294u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemUpdated: begin");
		HandleEvent(properties);
		ULS.SendTraceTag(139295u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemUpdated: end");
	}

	public override void ItemDeleted(SPItemEventProperties properties)
	{
		ULS.SendTraceTag(139296u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemDeleted: begin");
		HandleEvent(properties);
		ULS.SendTraceTag(139297u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityEventReceiver.ItemDeleted: end");
	}

	private void HandlePreEvent(SPItemEventProperties properties)
	{
		bool eventFiringEnabled = base.EventFiringEnabled;
		try
		{
			base.EventFiringEnabled = false;
			using (new SPMonitoredScope("CommunityEventReceiver::HandlPreEvent"))
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					using SPSite sPSite = new SPSite(properties.Web.Site.ID);
					using SPWeb web = sPSite.OpenWeb(properties.Web.ID);
					EventCache.Instance.HandlePreChange(EventCache.Instance.RecordChange(web, properties), properties);
				});
			}
		}
		finally
		{
			base.EventFiringEnabled = eventFiringEnabled;
		}
	}

	private void HandleEvent(SPItemEventProperties properties)
	{
		bool eventFiringEnabled = base.EventFiringEnabled;
		try
		{
			base.EventFiringEnabled = false;
			using (new SPMonitoredScope("CommunityEventReceiver::HandleEvent"))
			{
				EventChangeRecord ecr = null;
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					using SPSite sPSite = new SPSite(properties.Web.Site.ID);
					using SPWeb web = sPSite.OpenWeb(properties.Web.ID);
					ecr = EventCache.Instance.HandleChange(web, properties);
				});
				if (ecr != null && ecr.SocialPostCreationData != null)
				{
					FeedNotificationUtils.AddSocialPostNotification(properties.Web, ecr.SocialPostCreationData);
				}
			}
		}
		finally
		{
			base.EventFiringEnabled = eventFiringEnabled;
		}
	}
}
