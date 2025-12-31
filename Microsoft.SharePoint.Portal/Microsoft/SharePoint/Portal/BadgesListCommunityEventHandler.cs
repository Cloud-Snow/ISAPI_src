using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.SharePoint.Portal;

internal class BadgesListCommunityEventHandler : BaseCommunityEventHandler
{
	internal override Guid[] RequiredFields => new Guid[1] { SPBuiltInFieldId.Title };

	internal override int HandledTemplateType => 100;

	internal override void HandleEvent(SPItemEventProperties properties, EventChangeRecord record)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("Update Badge properties", TaggingUtilities.ReserveTag(5247196u), TaggingUtilities.ReserveTag(5247197u), TaggingUtilities.ReserveTag(5247199u));
		try
		{
			if (properties.EventType != SPEventReceiverType.ItemUpdated && properties.EventType != SPEventReceiverType.ItemDeleted)
			{
				ULS.SendTraceTag(3465308u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "BadgesListCommunityEventHandler.HandleEvent: No items updated or deleted");
				sPReliabilityMonitor.Success();
				return;
			}
			SPList list = record.GetList("members", () => FunctionalityEnablers.GetCommunityList(record.Web, FunctionalityEnablers.CommunityListType.MembersList));
			if (list == null)
			{
				ULS.SendTraceTag(3465309u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "BadgesListCommunityEventHandler.HandleEvent: Members list is null");
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_FeatureActivation_MembersListRequiredInWeb));
			}
			string value = BaseCommunityEventHandler.ParseAsString(record[SPBuiltInFieldId.Title]).Value;
			SPQuery sPQuery = new SPQuery();
			string text = "<Where><Eq><FieldRef LookupId='TRUE' Name='GiftedBadgeLookup' /><Value Type='Number'>" + properties.ListItemId + "</Value></Eq></Where>";
			SPField sPField = list.Fields[CommunitiesConstants.CommunityMembership_GiftedBadgeLookup_FieldId];
			if (sPField.Indexed)
			{
				text += "<OrderBy Override='TRUE' UseIndexForOrderBy='TRUE' />";
			}
			sPQuery.Query = text;
			sPQuery.RowLimit = checked((uint)CommunitiesConstants.MaxMembersPerGiftedBadge);
			SPListItemCollection items = list.GetItems(sPQuery);
			foreach (SPListItem item in items)
			{
				item[CommunitiesConstants.CommunityMembership_GiftedBadgeText_FieldId] = value;
				record.AddDirtyItem(item);
			}
			sPReliabilityMonitor.Success();
		}
		catch (Exception ex)
		{
			string text2 = "Unexpected exception when updating badge properties: " + ex.Message;
			sPReliabilityMonitor.UnexpectedFailure(text2);
			ULS.SendTraceTag(5247200u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, text2);
			throw;
		}
	}
}
