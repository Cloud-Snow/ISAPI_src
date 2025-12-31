using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.SharePoint.Portal;

internal class MembersListCommunityEventHandler : BaseCommunityEventHandler
{
	internal override Guid[] RequiredFields => new Guid[2]
	{
		CommunitiesConstants.CommunityMembership_GiftedBadgeLookup_FieldId,
		CommunitiesConstants.CommunityMembership_GiftedBadgeText_FieldId
	};

	internal override int HandledTemplateType => CommunitiesConstants.MembersList_TemplateType;

	internal override void HandleEvent(SPItemEventProperties properties, EventChangeRecord record)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Update Member Badge", TaggingUtilities.ReserveTag(5247190u), TaggingUtilities.ReserveTag(5247191u), TaggingUtilities.ReserveTag(5247194u), properties.UserLoginName, properties.Site.SiteSubscription.Id);
		try
		{
			if (properties.EventType != SPEventReceiverType.ItemUpdated)
			{
				ULS.SendTraceTag(3465303u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "MembersListCommunityEventHandler.HandleEvent: No items updated or deleted");
				sPReliabilityMonitor.Success();
			}
			else if (!UpdateBadges(properties, record))
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5247192u), "Member does not have a badge to update");
				ULS.SendTraceTag(3465304u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "MembersListCommunityEventHandler.HandleEvent: Member does not have a badge to update");
			}
			else
			{
				sPReliabilityMonitor.Success();
			}
		}
		catch (Exception ex)
		{
			string text = "Unexpected exception when updating member badge: " + ex.Message;
			sPReliabilityMonitor.UnexpectedFailure(text);
			ULS.SendTraceTag(5247195u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, text);
			throw;
		}
	}

	private static bool UpdateBadges(SPItemEventProperties properties, EventChangeRecord record)
	{
		SPList list = record.GetList("properties");
		SPList list2 = record.GetList("badges", () => FunctionalityEnablers.GetCommunityList(record.Web, FunctionalityEnablers.CommunityListType.BadgesList));
		if (list2 == null)
		{
			ULS.SendTraceTag(3465306u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "MembersListCommunityEventHandler.HandleEvent: BadgeList is null");
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_GiftedBadges_GiftedBadgesListMissing));
		}
		SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(BaseCommunityEventHandler.ParseAsString(record[CommunitiesConstants.CommunityMembership_GiftedBadgeLookup_FieldId]).Value);
		int lookupId = sPFieldLookupValue.LookupId;
		string value = string.Empty;
		if (lookupId != 0)
		{
			try
			{
				SPListItem listItem = record.GetListItem(list2, lookupId);
				value = (string)listItem[SPBuiltInFieldId.Title];
			}
			catch (ArgumentException)
			{
			}
		}
		string value2 = BaseCommunityEventHandler.ParseAsString(record[CommunitiesConstants.CommunityMembership_GiftedBadgeText_FieldId]).Value;
		if (!value2.Equals(value))
		{
			SPListItem listItem2 = record.GetListItem(list, properties.ListItemId);
			listItem2[CommunitiesConstants.CommunityMembership_GiftedBadgeText_FieldId] = value;
			record.AddDirtyItem(listItem2);
		}
		return lookupId != 0;
	}
}
