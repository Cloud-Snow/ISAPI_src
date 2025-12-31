using System;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.SharePoint.Portal;

internal sealed class CommunityAccessRequestsEventReceiver : SPItemEventReceiver
{
	public override void ItemUpdated(SPItemEventProperties properties)
	{
		try
		{
			base.EventFiringEnabled = false;
			base.ItemUpdated(properties);
			int num = (int)properties.ListItem[CommunitiesConstants.AccessRequestsListStatusFieldId];
			if (num == CommunitiesConstants.AccessRequestsListStatusApprove)
			{
				string text = properties.ListItem[CommunitiesConstants.AccessRequestsListInheritingRequestedWebIdFieldId] as string;
				if (string.IsNullOrEmpty(text))
				{
					return;
				}
				Guid guid = new Guid(text);
				if (!(guid != Guid.Empty))
				{
					return;
				}
				using SPSite sPSite = new SPSite(properties.SiteId);
				using SPWeb sPWeb = sPSite.OpenWeb(guid);
				EventChangeRecord eventChangeRecord = new EventChangeRecord(sPWeb);
				if (sPWeb.WebTemplate == CommunitiesConstants.CommunityTemplateName)
				{
					int id = (int)properties.ListItem[CommunitiesConstants.AccessRequestsListRequestedForUserIdFieldId];
					SPUser byID = sPWeb.SiteUsers.GetByID(id);
					CommunityUtils.EnsureUserInMembersList(eventChangeRecord, byID);
					eventChangeRecord.UpdateDirtyItems();
				}
				else
				{
					ULS.SendTraceTag(791829u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityAccessRequestsEventReceiver.ItemUpdated() The requested web {0} for this access request is not a community site. Skipping adding to members list.", sPWeb);
				}
				return;
			}
			ULS.SendTraceTag(791830u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "CommunityAccessRequestsEventReceiver.ItemUpdated() The status of the access request is not approved yet. Skipping adding to members list.");
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(791831u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "CommunityAccessRequestsEventReceiver.ItemUpdated() exception {0}", ex.Message);
		}
		catch (UnauthorizedAccessException ex2)
		{
			ULS.SendTraceTag(791832u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "CommunityAccessRequestsEventReceiver.ItemUpdated() exception {0}", ex2.Message);
		}
		finally
		{
			base.EventFiringEnabled = true;
		}
	}
}
