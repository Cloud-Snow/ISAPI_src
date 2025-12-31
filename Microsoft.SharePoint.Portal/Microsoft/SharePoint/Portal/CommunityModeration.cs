using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.ReputationModel;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

[ClientCallableType(Name = "CommunityModeration", ServerTypeId = "{2007E496-DB6F-4808-A8BF-9EB98EB6D0F3}")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public static class CommunityModeration
{
	[ClientCallable]
	public static int ReportAbuse(string listID, int itemID, string comment)
	{
		int num = 0;
		SPListItem sPListItem = CommunityUtils.TryGetItem(listID, itemID);
		if (sPListItem != null)
		{
			return ReportAbuse(sPListItem, comment);
		}
		throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_ItemNotFound));
	}

	[ClientCallable]
	public static void ApproveReportedItems(string listID, string itemIDs)
	{
		if (!CommunityUtils.HasModeratorRights())
		{
			throw new SecurityException(SPResource.GetString(CultureInfo.CurrentUICulture, "AccessDenied"));
		}
		SPWeb web = SPContext.Current.Web;
		string[] array = itemIDs.Split(',');
		List<int> list = new List<int>();
		string[] array2 = array;
		foreach (string s in array2)
		{
			if (int.TryParse(s, out var result))
			{
				list.Add(result);
				continue;
			}
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_ItemNotFound));
		}
		DeleteAbuseReports(web, new Guid(listID), list, clearAbuseReportsFields: true);
	}

	internal static void DeleteAbuseReports(SPWeb web, Guid listId, List<int> discussionItemIds, bool clearAbuseReportsFields = false)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(web.Site.ID);
			using SPWeb sPWeb = sPSite.OpenWeb(web.ID);
			SPList communityList = FunctionalityEnablers.GetCommunityList(sPWeb, FunctionalityEnablers.CommunityListType.AbuseReportsList);
			SPList sPList = sPWeb.Lists[listId];
			if (sPList != null && communityList != null)
			{
				foreach (int discussionItemId in discussionItemIds)
				{
					SPListItem itemById = sPList.GetItemById(discussionItemId);
					if (itemById != null)
					{
						StringBuilder stringBuilder = new StringBuilder();
						SPFieldLookupValueCollection sPFieldLookupValueCollection = itemById[CommunitiesConstants.AbuseReports_Lookup_FieldId] as SPFieldLookupValueCollection;
						foreach (SPFieldLookupValue item in sPFieldLookupValueCollection)
						{
							stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "<Method>\r\n                <SetList Scope=\"Request\">{0}</SetList>\r\n                <SetVar Name=\"ID\">{1}</SetVar>\r\n                <SetVar Name=\"Cmd\">Delete</SetVar>\r\n              </Method>", new object[2]
							{
								communityList.ID,
								item.LookupId.ToString(CultureInfo.InvariantCulture)
							}));
						}
						string strBatchData = string.Format(CultureInfo.InvariantCulture, "<?xml version=\"1.0\" encoding=\"UTF-8\"?><Batch>{0}</Batch>", new object[1] { stringBuilder.ToString() });
						sPWeb.ProcessBatchData(strBatchData);
						if (clearAbuseReportsFields)
						{
							itemById[CommunitiesConstants.AbuseReports_Count_FieldId] = 0;
							itemById[CommunitiesConstants.AbuseReports_Lookup_FieldId] = new SPFieldLookupValueCollection();
							itemById.SystemUpdate();
						}
					}
				}
				return;
			}
		});
	}

	internal static int ReportAbuse(SPListItem discussionItem, string comment)
	{
		if (discussionItem == null)
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_ItemRequired));
		}
		SPContext sPContext = SPContext.Current;
		if (sPContext == null)
		{
			sPContext = SPContext.GetContext(discussionItem.ParentList.ParentWeb);
		}
		SPWeb web = sPContext.Web;
		VerifyReportAbuse(web, discussionItem);
		int abuseReportsCount = 0;
		SPList communityList = FunctionalityEnablers.GetCommunityList(web, FunctionalityEnablers.CommunityListType.AbuseReportsList);
		if (communityList != null)
		{
			SPListItem abuseReportItem = GetAbuseReportForUser(communityList, discussionItem, web.CurrentUser);
			if (abuseReportItem != null)
			{
				abuseReportItem[CommunitiesConstants.AbuseReports_Comments_FieldId] = comment;
				abuseReportItem.Update();
			}
			else
			{
				abuseReportItem = GetAbuseReportForUser(communityList, discussionItem, web.CurrentUser);
				if (abuseReportItem == null)
				{
					abuseReportItem = communityList.AddItem();
					abuseReportItem[CommunitiesConstants.AbuseReports_Comments_FieldId] = comment;
					abuseReportItem[CommunitiesConstants.AbuseReports_Reporter_FieldId] = web.CurrentUser.ID.ToString(CultureInfo.InvariantCulture);
					abuseReportItem[CommunitiesConstants.AbuseReports_DiscussionItemId_FieldId] = discussionItem.ID;
					abuseReportItem.Update();
					ElevatedPrivilegesHelper.RunElevated(discussionItem, checked(delegate
					{
						if (discussionItem != null)
						{
							SPFieldLookupValueCollection sPFieldLookupValueCollection = discussionItem[CommunitiesConstants.AbuseReports_Lookup_FieldId] as SPFieldLookupValueCollection;
							SPFieldLookupValue item = new SPFieldLookupValue(abuseReportItem.ID, abuseReportItem.ID.ToString(CultureInfo.InvariantCulture));
							sPFieldLookupValueCollection.Add(item);
							discussionItem[CommunitiesConstants.AbuseReports_Lookup_FieldId] = sPFieldLookupValueCollection;
							object obj = discussionItem[CommunitiesConstants.AbuseReports_Count_FieldId];
							if (obj != null)
							{
								abuseReportsCount = BaseCommunityEventHandler.ParseAsInt(obj);
							}
							abuseReportsCount++;
							discussionItem[CommunitiesConstants.AbuseReports_Count_FieldId] = abuseReportsCount;
							discussionItem.SystemUpdate();
						}
					}));
				}
			}
		}
		return abuseReportsCount;
	}

	private static void VerifyReportAbuse(SPWeb web, SPListItem item)
	{
		if (!CommunityUtils.IsReportAbuseEnabled(web))
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_AbuseReports_Disabled));
		}
		if (!item.Fields.Contains(CommunitiesConstants.AbuseReports_Count_FieldId) || !item.Fields.Contains(CommunitiesConstants.AbuseReports_Lookup_FieldId))
		{
			throw new SPException(StringResourceManager.GetString(LocStringId.Communities_ReputationModel_FieldsRequired));
		}
	}

	private static SPListItem GetAbuseReportForUser(SPList abuseReportsList, SPListItem discussionItem, SPUser user)
	{
		SPListItem result = null;
		string internalName = abuseReportsList.Fields[CommunitiesConstants.AbuseReports_Reporter_FieldId].InternalName;
		string internalName2 = abuseReportsList.Fields[CommunitiesConstants.AbuseReports_DiscussionItemId_FieldId].InternalName;
		string text = ((user != null) ? user.ID.ToString(CultureInfo.InvariantCulture) : string.Empty);
		SPQuery sPQuery = new SPQuery();
		sPQuery.RowLimit = 1u;
		sPQuery.Query = string.Format(CultureInfo.InvariantCulture, CommunitiesConstants.camlWhereClause2, internalName, "Text", text, internalName2, "Number", discussionItem.ID.ToString(CultureInfo.InvariantCulture));
		SPListItemCollection sPListItemCollection = null;
		try
		{
			sPListItemCollection = abuseReportsList.GetItems(sPQuery);
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(895105u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.High, "Exception while trying to get abuse report from abuse reports list {0}.", ex.Message);
		}
		if (sPListItemCollection != null && sPListItemCollection.Count > 0)
		{
			result = sPListItemCollection[0];
		}
		return result;
	}
}
