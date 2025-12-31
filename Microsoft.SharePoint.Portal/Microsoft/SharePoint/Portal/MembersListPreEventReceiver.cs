using System;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.SharePoint.Portal;

public sealed class MembersListPreEventReceiver : SPItemEventReceiver
{
	public override void ItemUpdating(SPItemEventProperties properties)
	{
		ULS.SendTraceTag(2889688u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "MembersListPreEventReceiver.ItemUpdating: begin");
		SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(Convert.ToString(properties.ListItem[CommunitiesConstants.CommunityMembership_GiftedBadgeLookup_FieldId], CultureInfo.InvariantCulture));
		SPFieldLookupValue sPFieldLookupValue2 = new SPFieldLookupValue(Convert.ToString(properties.AfterProperties["GiftedBadgeLookup"], CultureInfo.InvariantCulture));
		int lookupId = sPFieldLookupValue.LookupId;
		int lookupId2 = sPFieldLookupValue2.LookupId;
		if (lookupId != lookupId2 && lookupId2 > 0)
		{
			SPQuery sPQuery = new SPQuery();
			string text = "<Where><Eq><FieldRef LookupId='TRUE' Name='GiftedBadgeLookup' /><Value Type='Number'>" + lookupId2 + "</Value></Eq></Where>";
			SPField sPField = properties.List.Fields[CommunitiesConstants.CommunityMembership_GiftedBadgeLookup_FieldId];
			if (sPField.Indexed)
			{
				text += "<OrderBy Override='TRUE' UseIndexForOrderBy='TRUE' />";
			}
			sPQuery.Query = text;
			sPQuery.ViewFields = "<FieldRef Name='ID' />";
			sPQuery.ViewFieldsOnly = true;
			sPQuery.RowLimit = checked((uint)CommunitiesConstants.MaxMembersPerGiftedBadge);
			SPListItemCollection items = properties.List.GetItems(sPQuery);
			if (items.Count >= CommunitiesConstants.MaxMembersPerGiftedBadge)
			{
				properties.Status = SPEventReceiverStatus.CancelWithError;
				properties.ErrorMessage = StringResourceManager.GetString(LocStringId.Communities_GiftedBadges_MaxMembersPerGiftedBadgeLimitExceeded);
				ULS.SendTraceTag(2889689u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Medium, "MembersListPreEventReceiver.ItemUpdating: Member Update Canceled");
			}
		}
		ULS.SendTraceTag(2889690u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Verbose, "MembersListPreEventReceiver.ItemUpdating: end");
	}
}
