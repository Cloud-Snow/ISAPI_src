using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Social;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ReputationModel;

[ClientCallableType(Name = "Reputation", ServerTypeId = "{D9C758A9-D32D-4C9C-AB60-46FD8B3C79B7}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class Reputation
{
	[ClientCallable]
	public static int SetLike(string listID, int itemID, bool like)
	{
		int num = 0;
		ULS.SendTraceTag(3487122u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "Liking item {0} in list {1}.", itemID.ToString(CultureInfo.InvariantCulture), listID);
		try
		{
			SPListItem sPListItem = TryGetItem(listID, itemID);
			if (sPListItem == null)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_ItemNotFound), 0);
			}
			if (sPListItem.Web.Site.ReadOnly)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_InvalidRequest_SiteReadOnly), 8);
			}
			num = ElevatedPrivilegesHelper.SetLike(sPListItem, like);
			try
			{
				if (like)
				{
					AddListItemLikeRateNotification(sPListItem.ParentList.ParentWeb, sPListItem);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2209867u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "Reputation.SetLike(): exception while makiing feed notification: {0}", ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(3487123u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "Liking failed for item {0} of list {1} for Exception: {2}", itemID.ToString(CultureInfo.InvariantCulture), listID, ex2.ToString());
			throw;
		}
		ULS.SendTraceTag(3487124u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "Liking succeeded for item {0} in list {1}.", itemID.ToString(CultureInfo.InvariantCulture), listID);
		return num;
	}

	[ClientCallable]
	public static double SetRating(string listID, int itemID, int rating)
	{
		double num = 0.0;
		ULS.SendTraceTag(3487125u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "Rating item {0} in list {1}.", itemID.ToString(CultureInfo.InvariantCulture), listID);
		try
		{
			SPListItem sPListItem = TryGetItem(listID, itemID);
			if (Microsoft.Office.Server.ReputationModel.BasicReputationHelper.EnsureReputation(sPListItem))
			{
				using SPSite sPSite = new SPSite(sPListItem.Web.Url);
				using SPWeb sPWeb = sPSite.OpenWeb();
				SPList sPList = sPWeb.Lists[sPListItem.ParentList.ID];
				sPListItem = sPList.GetItemById(sPListItem.ID);
			}
			if (sPListItem == null)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_ItemNotFound), 0);
			}
			if (sPListItem.Web.Site.ReadOnly)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_InvalidRequest_SiteReadOnly), 8);
			}
			num = ElevatedPrivilegesHelper.SetRating(sPListItem, rating);
			try
			{
				if (rating > 3)
				{
					AddListItemLikeRateNotification(sPListItem.ParentList.ParentWeb, sPListItem, rating);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(2209868u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "Reputation.SetLike(): exception while makiing feed notification: {0}", ex.ToString());
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(3487126u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "Rating failed for item {0} of list {1} for Exception: {2}", itemID.ToString(CultureInfo.InvariantCulture), listID, ex2.ToString());
			throw;
		}
		ULS.SendTraceTag(3487127u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Monitorable, "Rating succeeded for item {0} in list {1}.", itemID.ToString(CultureInfo.InvariantCulture), listID);
		return num;
	}

	private static SPListItem TryGetItem(string listID, int itemID)
	{
		SPListItem result = null;
		if (SPContext.Current != null && SPContext.Current.Web != null)
		{
			if (!Guid.TryParse(listID, out var result2))
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_InvalidListID), 2);
			}
			SPList list = SPContext.Current.Web.Lists.GetList(result2, fetchMetadata: false);
			if (list == null)
			{
				throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_ListNotFound), 1);
			}
			result = list.GetItemById(itemID);
		}
		return result;
	}

	private static void AddListItemLikeRateNotification(SPWeb web, SPListItem listItem, int rating = -1)
	{
		if (web == null)
		{
			return;
		}
		SPUser currentUser = web.CurrentUser;
		if (currentUser != null)
		{
			string postDefinitionName = "Microsoft.SharePoint.Microfeed.ListItemLike";
			string securityUrl = null;
			List<SPSocialPostDefinitionDataItem> list = new List<SPSocialPostDefinitionDataItem>();
			list.Add(Microsoft.Office.Server.UserProfiles.CommonFeedNotificationUtils.GetDataItemForListItem(web, listItem, out securityUrl));
			if (rating > 3)
			{
				postDefinitionName = "Microsoft.SharePoint.Microfeed.ListItemRate";
				list.Add(new SPSocialPostDefinitionDataItem
				{
					ItemType = SPSocialPostDefinitionDataItemType.Text,
					PlaceholderName = "{Rating}",
					Text = rating.ToString(CultureInfo.InvariantCulture)
				});
			}
			Microsoft.Office.Server.UserProfiles.CommonFeedNotificationUtils.AddFeedNotification(currentUser, web, postDefinitionName, Microsoft.Office.Server.UserProfiles.ActivitiesPrivacyOptions.RatingItem, list.ToArray(), new Uri(securityUrl));
		}
	}
}
