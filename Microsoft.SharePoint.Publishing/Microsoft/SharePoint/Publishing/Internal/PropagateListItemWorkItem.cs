using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Internal;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class PropagateListItemWorkItem
{
	private List<Guid> listItemIds;

	public Guid siteId { get; set; }

	public Guid webId { get; set; }

	public Guid listId { get; set; }

	public List<Guid> itemIds
	{
		get
		{
			return listItemIds;
		}
		set
		{
			listItemIds = value;
		}
	}

	private void Enque()
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(siteId);
			ULS.SendTraceTag(1406733u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "Propagate List Item work item enqueing");
			sPSite.AddWorkItem(default(Guid), DateTime.UtcNow, PropagateListItemJob.PropagateListItemWorkItemGuid, webId, listId, 1, fSetWebId: false, Guid.Empty, Guid.Empty, 0, null, Serialize(this), Guid.Empty);
		});
	}

	public PropagateListItemWorkItem()
	{
	}

	public static void CreateAndEnqueueWorkItem(Guid site, Guid web, Guid list, List<Guid> items)
	{
		using SPSite sPSite = new SPSite(site);
		using SPWeb sPWeb = sPSite.OpenWeb(web);
		SPList sPList = sPWeb.Lists[list];
		PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(sPList.ParentWeb);
		if (sPList.ID == publishingWeb.PagesListId)
		{
			foreach (Guid item in items)
			{
				SPListItem itemByUniqueId = sPList.GetItemByUniqueId(item);
				VariationWorkItemHelper.EnqueuePropagatePageWorkItem(sPSite, sPWeb, itemByUniqueId.ID, VariationJobType.SyncPagesButtonClick, DateTime.UtcNow, null);
			}
			return;
		}
		PropagateListItemWorkItem propagateListItemWorkItem = new PropagateListItemWorkItem(site, web, list, items);
		propagateListItemWorkItem.Enque();
	}

	private PropagateListItemWorkItem(Guid site, Guid web, Guid list, List<Guid> items)
	{
		siteId = site;
		webId = web;
		listId = list;
		listItemIds = items;
	}

	public static PropagateListItemWorkItem Deserialize(string str)
	{
		PropagateListItemWorkItem result = new PropagateListItemWorkItem();
		try
		{
			result = CommonUtilities.DeserializeObjectFromXml<PropagateListItemWorkItem>(str);
		}
		catch (InvalidOperationException ex)
		{
			ULS.SendTraceTag(1406734u, ULSCat.msoulscat_CMS_SiteManagement, ULSTraceLevel.Unexpected, "Aborting variations operation because payload was not in the expected format: {0}. Exception: {1}", str, ex.Message);
		}
		return result;
	}

	public static string Serialize(PropagateListItemWorkItem obj)
	{
		return CommonUtilities.SerializeObjectToXml(obj);
	}
}
