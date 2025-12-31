using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.Script.Serialization;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class SPSharingLinksList
{
	internal static class FieldIds
	{
		internal static Guid SharingDocId = new Guid("BAD902C4-275D-4172-B4E6-370A2810C402");

		internal static Guid CurrentLink = new Guid("20C72202-7B6C-4F5C-B6A3-50467C01A7F0");

		internal static Guid AvailableLinks = new Guid("3108F235-B58A-458E-A66E-DB48DC530067");
	}

	internal delegate void GetLinksListCallback(SPSharingLinksList sharingLinksList);

	internal const string _VTI_SHARINGLINKS_LISTID = "_VTI_SHARINGLINKSLISTID";

	private readonly SPWeb webForList;

	private readonly SPList sharingLinksList;

	internal SPSharingLinksList(SPWeb web, bool createIfAbsent)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		webForList = web;
		bool incompatibleListWithSameNameExists = false;
		bool flag = false;
		if (!TryGetListCore(webForList, out sharingLinksList, out incompatibleListWithSameNameExists))
		{
			flag = createIfAbsent;
		}
		if (flag)
		{
			ULS.SendTraceTag(8201744u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSharingLinksList::SPSharingLinksList (constructor) - Create sharing links list start.");
			sharingLinksList = CreateList(incompatibleListWithSameNameExists);
			ULS.SendTraceTag(8201745u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Monitorable, "SPSharingLinksList::SPSharingLinksList (constructor) - Create sharing links list success.");
		}
		else if (sharingLinksList == null)
		{
			ArgumentException ex = new ArgumentException(SPResource.GetString(CultureInfo.CurrentUICulture, "AccessRequestList_CreateFailedListMissingOnWeb"));
			ULS.SendTraceTag(8201746u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingLinksList::SPSharingLinksList (constructor) - Did not find the sharing links list. Exception: {0}", ex);
			throw ex;
		}
	}

	internal static Guid GetSharingLinksListId(SPWeb web)
	{
		Guid result = Guid.Empty;
		if (web != null && web.AllProperties != null && web.AllProperties.ContainsKey("_VTI_SHARINGLINKSLISTID"))
		{
			string text = (string)web.AllProperties["_VTI_SHARINGLINKSLISTID"];
			string[] array = text.Split(',');
			if (array != null && array.Length > 1)
			{
				if (!Guid.TryParse(array[0], out result))
				{
					result = Guid.Empty;
					ULS.SendTraceTag(8201747u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingLinksList::GetSharingLinksListId - Failed to parse sharing links list Id {0} at location {1}", array[0], web.Url);
				}
			}
			else
			{
				ULS.SendTraceTag(8201748u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingLinksList::GetSharingLinksListId - Failed to parse sharing links list Id out of the ListId web property: {0}, location: {1}", text, web.Url);
			}
		}
		else
		{
			ULS.SendTraceTag(8201749u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingLinksList::GetSharingLinksListId - Did not find the sharing links list Id in the web property bag at location {0}", web.Url);
		}
		return result;
	}

	internal static void SetupSharingLinksIdsInPropertyBag(SPWeb web, SPList list)
	{
		if (web != null && list != null)
		{
			web.AllProperties.Add("_VTI_SHARINGLINKSLISTID", list.ID.ToString() + "," + list.Title);
		}
		else
		{
			ULS.SendTraceTag(8201750u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingLinksList::SetupSharingLinksIdsInPropertyBag - Null web or list object");
		}
	}

	internal static void CleanSharingLinksIdsInPropertyBag(SPWeb web)
	{
		if (web != null && web.AllProperties.ContainsKey("_VTI_SHARINGLINKSLISTID"))
		{
			web.AllProperties.Remove("_VTI_SHARINGLINKSLISTID");
		}
		else
		{
			ULS.SendTraceTag(8201751u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingLinksList::SetupSharingLinksIdsInPropertyBag - Null web or no sharing links list Id present in the web property bag");
		}
	}

	private SPList CreateList(bool appendGuidToListName)
	{
		SPList sPList = null;
		string text = SPResource.GetString(CultureInfo.CurrentCulture, "SharingLinksList_ListName");
		text = (appendGuidToListName ? (text + Guid.NewGuid().ToString("N")) : text);
		Guid uniqueID = webForList.Lists.Add(text, SPResource.GetString(CultureInfo.CurrentCulture, "SharingLinksList_ListDescription"), SPListTemplateType.SharingLinks);
		sPList = webForList.Lists[uniqueID];
		CleanSharingLinksIdsInPropertyBag(webForList);
		SetupSharingLinksIdsInPropertyBag(webForList, sPList);
		SetListProperties(sPList);
		SetupListPermissions(sPList);
		AddIndicesToList(sPList);
		sPList.Update();
		webForList.Update();
		return sPList;
	}

	private void SetupListPermissions(SPList list)
	{
		SPSharingPermissionsHelper.EnsureUniquePermissions(list, copyRoleAssignments: false);
	}

	private void SetListProperties(SPList list)
	{
		list.Hidden = true;
		list.ReadSecurity = 1;
		list.WriteSecurity = 1;
		list.RequestAccessEnabled = false;
		list.NoCrawl = true;
		list.RestrictUserUpdates = true;
		list.DisableGridEditing = true;
	}

	private void AddIndicesToList(SPList list)
	{
		try
		{
			SPFieldIndexCollection fieldIndexes = list.FieldIndexes;
			SPField sPField = list.Fields[FieldIds.SharingDocId];
			if (sPField != null)
			{
				fieldIndexes.Add(sPField);
				sPField.EnforceUniqueValues = true;
				sPField.Update(pushChangesToLists: true);
			}
			else
			{
				ULS.SendTraceTag(8201752u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingLinksList.AddIndicesToList() - Did not find the 'SharingDocId' field in the sharing links list {0}.", list.ID);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8201753u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingLinksList.AddIndicesToList() - Failed to update the index or field with 'SharingDocId'. Exception: {0}", ex);
		}
	}

	internal static void GetSharingLinksList(SPWeb web, bool createIfAbsent, GetLinksListCallback linksListCallback)
	{
		if (web == null)
		{
			ULS.SendTraceTag(8201754u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "SPSharingLinksList::GetSharingLinksList - No SPWeb object provided.");
			return;
		}
		SPSecurity.RunWithSystemSiteAndWeb(web, delegate(SPSite systemSite, SPWeb systemWeb)
		{
			SPSharingLinksList sPSharingLinksList = null;
			try
			{
				sPSharingLinksList = new SPSharingLinksList(systemWeb, createIfAbsent);
				if (sPSharingLinksList == null)
				{
					ULS.SendTraceTag(8201755u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "SPSharingLinksList::GetSharingLinksList - Failed to open the sharing links list. Web URL: {0}", systemWeb.Url);
				}
			}
			catch (Exception)
			{
				ULS.SendTraceTag(8201756u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "SPSharingLinksList::GetSharingLinksList - List has not yet been created. Web URL: {0}", systemWeb.Url);
			}
			linksListCallback(sPSharingLinksList);
		});
	}

	internal static bool TryGetList(SPWeb web, out SPList sharingLinksList)
	{
		bool incompatibleListWithSameNameExists;
		bool flag = TryGetListCore(web, out sharingLinksList, out incompatibleListWithSameNameExists);
		ULS.SendTraceTag(8201757u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "SPSharingLinksList.TryGetList(): TryGetListCore return value: {0}, IncompatibleListWithSameNameExists: {1}", flag, incompatibleListWithSameNameExists);
		return flag;
	}

	internal static bool TryGetListCore(SPWeb web, out SPList sharingLinksList, out bool incompatibleListWithSameNameExists)
	{
		SPList templist = null;
		sharingLinksList = null;
		incompatibleListWithSameNameExists = false;
		if (web != null)
		{
			Guid sharingLinksListId = GetSharingLinksListId(web);
			if (sharingLinksListId != Guid.Empty && web.Lists != null)
			{
				try
				{
					templist = web.Lists.GetListById(sharingLinksListId, bThrowException: true);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(8201758u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Did not find the sharing links list. Exception: {0}", ex);
				}
			}
			if (templist == null)
			{
				string text = SPResource.GetString(CultureInfo.CurrentCulture, "SharingLinksList_ListName");
				if (!string.IsNullOrEmpty(text))
				{
					try
					{
						templist = web.Lists[text];
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(8201759u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Did not find the sharing links list. Exception: {0}", ex2);
					}
				}
				if (templist != null && templist.BaseTemplate == SPListTemplateType.SharingLinks)
				{
					SPSecurity.RunWithElevatedPrivileges(delegate
					{
						using SPSite sPSite = new SPSite(web.Site.ID);
						using SPWeb sPWeb = sPSite.OpenWeb(web.ServerRelativeUrl);
						ULS.SendTraceTag(8201760u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Updating the sharing links list ID in the SPWeb.AllProperties.");
						sPWeb.AllowUnsafeUpdates = true;
						CleanSharingLinksIdsInPropertyBag(sPWeb);
						if (templist != null)
						{
							SetupSharingLinksIdsInPropertyBag(sPWeb, templist);
						}
						sPWeb.Update();
					});
				}
			}
		}
		if (templist != null)
		{
			if (templist.BaseTemplate == SPListTemplateType.SharingLinks)
			{
				sharingLinksList = templist;
			}
			else
			{
				incompatibleListWithSameNameExists = true;
			}
		}
		return sharingLinksList != null;
	}

	internal static SharingLinkKind DetermineLinkKind(SPShareByLinkHelper.SharingType type, bool isReadWrite)
	{
		SharingLinkKind result = SharingLinkKind.Uninitialized;
		switch (type)
		{
		case SPShareByLinkHelper.SharingType.Default:
			result = (isReadWrite ? SharingLinkKind.AnonymousEdit : SharingLinkKind.AnonymousView);
			break;
		case SPShareByLinkHelper.SharingType.Organization:
			result = (isReadWrite ? SharingLinkKind.OrganizationEdit : SharingLinkKind.OrganizationView);
			break;
		}
		return result;
	}

	internal bool EnableSharingLink(Guid sharingDocId, SharingLinkKind linkKind, bool setAsCurrentLink)
	{
		return EnableSharingLink(sharingDocId, linkKind, DateTime.MaxValue, setAsCurrentLink);
	}

	internal bool EnableSharingLink(Guid sharingDocId, SharingLinkKind linkKind, DateTime? expirationDateTime, bool setAsCurrentLink)
	{
		if (TryGetSharingLinksItem(sharingDocId, out var linkItem))
		{
			return EnableSharingLink(linkItem, sharingDocId, linkKind, expirationDateTime, setAsCurrentLink);
		}
		List<SharingLinkInfo> list = new List<SharingLinkInfo>();
		SharingLinkInfo item = new SharingLinkInfo(linkKind, expirationDateTime);
		list.Add(item);
		return SetSharingLinksItem(sharingDocId, linkKind, list);
	}

	internal bool EnableSharingLink(SPListItem sharingLinkInfoItem, Guid sharingDocId, SharingLinkKind linkKind, DateTime? expirationDateTime, bool setAsCurrentLink)
	{
		if (sharingLinkInfoItem != null)
		{
			SharingLinkInfo sharingLinkInfo = null;
			SharingLinkKind currentLink = GetCurrentLink(sharingLinkInfoItem);
			List<SharingLinkInfo> list = GetAvailableSharingLinks(sharingLinkInfoItem);
			if (list != null)
			{
				foreach (SharingLinkInfo item2 in list)
				{
					if (item2.LinkKind == linkKind)
					{
						sharingLinkInfo = item2;
					}
				}
			}
			if ((currentLink == SharingLinkKind.OrganizationEdit || currentLink == SharingLinkKind.OrganizationView) && linkKind == currentLink && sharingLinkInfo != null)
			{
				return true;
			}
			if (sharingLinkInfo == null)
			{
				if (list == null)
				{
					list = new List<SharingLinkInfo>();
				}
				SharingLinkInfo item = new SharingLinkInfo(linkKind, expirationDateTime);
				list.Add(item);
			}
			else if (setAsCurrentLink && linkKind != currentLink)
			{
				list.Remove(sharingLinkInfo);
				sharingLinkInfo = null;
			}
			else
			{
				sharingLinkInfo.IsActive = true;
				sharingLinkInfo.ExpirationDateTime = expirationDateTime;
			}
			currentLink = (setAsCurrentLink ? linkKind : currentLink);
			return SetSharingLinksItem(sharingLinkInfoItem, sharingDocId, currentLink, list);
		}
		return false;
	}

	internal bool DisableSharingLink(Guid sharingDocId, SharingLinkKind linkKind, DateTime? expirationDateTime)
	{
		if (TryGetSharingLinksItem(sharingDocId, out var linkItem))
		{
			return DisableSharingLink(linkItem, sharingDocId, linkKind, expirationDateTime);
		}
		List<SharingLinkInfo> list = new List<SharingLinkInfo>();
		SharingLinkInfo item = new SharingLinkInfo(linkKind, expirationDateTime, null, isActive: false);
		list.Add(item);
		return AddSharingLinksItem(sharingDocId, SharingLinkKind.Uninitialized, list);
	}

	internal bool DisableSharingLink(SPListItem sharingLinkInfoItem, Guid sharingDocId, SharingLinkKind linkKind, DateTime? expirationDateTime)
	{
		if (sharingLinkInfoItem != null)
		{
			List<SharingLinkInfo> list = GetAvailableSharingLinks(sharingLinkInfoItem);
			SharingLinkKind sharingLinkKind = GetCurrentLink(sharingLinkInfoItem);
			SharingLinkInfo sharingLinkInfo = null;
			if (list != null)
			{
				foreach (SharingLinkInfo item2 in list)
				{
					if (item2.LinkKind == linkKind && (!expirationDateTime.HasValue || (item2.ExpirationDateTime.HasValue && expirationDateTime == item2.ExpirationDateTime)))
					{
						sharingLinkInfo = item2;
					}
				}
			}
			if (sharingLinkInfo != null)
			{
				sharingLinkInfo.IsActive = false;
			}
			else
			{
				if (list == null)
				{
					list = new List<SharingLinkInfo>();
				}
				SharingLinkInfo item = new SharingLinkInfo(linkKind, expirationDateTime, null, isActive: false);
				list.Add(item);
			}
			if (sharingLinkKind == linkKind)
			{
				sharingLinkKind = SharingLinkKind.Uninitialized;
			}
			return SetSharingLinksItem(sharingLinkInfoItem, sharingDocId, sharingLinkKind, list);
		}
		ULS.SendTraceTag(8201761u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Failed to disable a sharing link in the sharing links list. DocId: {0}, LinkKind: {1}, ExpirationDateTime: {2}", sharingDocId.ToString(), linkKind.ToString(), expirationDateTime.HasValue ? expirationDateTime.ToString() : "N/A");
		return false;
	}

	internal bool RemoveAllSharingLinks(Guid sharingDocId)
	{
		if (TryGetSharingLinksItem(sharingDocId, out var linkItem))
		{
			bool flag = DisableSharingLink(linkItem, sharingDocId, SharingLinkKind.OrganizationView, null);
			return flag | DisableSharingLink(linkItem, sharingDocId, SharingLinkKind.OrganizationEdit, null);
		}
		ULS.SendTraceTag(8201762u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Did not find a sharing link entry in the sharing links list. DocId: {0}", sharingDocId.ToString());
		return false;
	}

	internal bool ContainsSharingLink(Guid sharingDocId, SharingLinkKind linkKind, DateTime? expirationDateTime)
	{
		if (TryGetSharingLinksItem(sharingDocId, out var linkItem))
		{
			List<SharingLinkInfo> availableSharingLinks = GetAvailableSharingLinks(linkItem);
			foreach (SharingLinkInfo item in availableSharingLinks)
			{
				if (item.LinkKind == linkKind && (!expirationDateTime.HasValue || expirationDateTime == item.ExpirationDateTime))
				{
					return true;
				}
			}
		}
		ULS.SendTraceTag(8201763u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Did not find a sharing link entry in the sharing links list. DocId: {0}, LinkKind: {1}, ExpirationDateTime: {2}", sharingDocId.ToString(), linkKind.ToString(), expirationDateTime.HasValue ? expirationDateTime.ToString() : "N/A");
		return false;
	}

	internal bool SetSharingLinksItem(Guid sharingDocId, SharingLinkKind currentLinkKind, List<SharingLinkInfo> sharingLinks)
	{
		SPListItem linkItem;
		bool flag = TryGetSharingLinksItem(sharingDocId, out linkItem);
		bool flag2 = false;
		if (flag)
		{
			return SetSharingLinksItem(linkItem, sharingDocId, currentLinkKind, sharingLinks);
		}
		return AddSharingLinksItem(sharingDocId, currentLinkKind, sharingLinks);
	}

	internal bool SetSharingLinksItem(SPListItem sharingLinkInfoItem, Guid sharingDocId, SharingLinkKind linkKind, List<SharingLinkInfo> sharingLinks)
	{
		bool flag = false;
		if (sharingLinkInfoItem != null)
		{
			flag = SetFieldValuesForSharingLinksItem(sharingLinkInfoItem, sharingDocId, linkKind, sharingLinks);
			try
			{
				if (flag)
				{
					sharingLinkInfoItem.SystemUpdate();
				}
				else
				{
					ULS.SendTraceTag(8201792u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Failed while trying to commit changes for a sharing link entry in the sharing links list. DocId: {0}, LinkKind: {1}, SharingLinks: {2}", sharingDocId.ToString(), linkKind.ToString(), (sharingLinks != null) ? sharingLinks.ToArray().ToString() : "N/A");
				}
			}
			catch (SPException ex)
			{
				flag = false;
				ULS.SendTraceTag(8201793u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception while trying to commit changes for a sharing link entry in the sharing links list. DocId: {0}, LinkKind: {1}, SharingLinks: {2}. Exception: {3}", sharingDocId.ToString(), linkKind.ToString(), (sharingLinks != null) ? sharingLinks.ToArray().ToString() : "N/A", ex);
			}
		}
		return flag;
	}

	internal bool TryGetSharingLinksItem(Guid sharingDocId, out SPListItem linkItem)
	{
		linkItem = null;
		SPQuery sPQuery = new SPQuery();
		sPQuery.Query = "<Where><Eq><FieldRef Name=\"SharingDocId\"></FieldRef><Value Type=\"Guid\">" + sharingDocId.ToString("B") + "</Value></Eq></Where>";
		sPQuery.ViewAttributes = "Scope=\"RecursiveAll\" ModerationType=\"Moderator\"";
		sPQuery.DatesInUtc = true;
		SPListItemCollection items = sharingLinksList.GetItems(sPQuery);
		if (items.Count == 0)
		{
			return false;
		}
		linkItem = items[0];
		return true;
	}

	internal List<SharingLinkInfo> GetAvailableSharingLinks(SPListItem linksItem)
	{
		if (linksItem == null)
		{
			return null;
		}
		object obj = linksItem[FieldIds.AvailableLinks];
		JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
		if (obj == null)
		{
			return null;
		}
		return javaScriptSerializer.Deserialize<List<SharingLinkInfo>>((string)obj);
	}

	internal List<SharingLinkInfo> GetAvailableSharingLinks(SPListItem linksItem, SharingLinkKind type)
	{
		return GetAvailableSharingLinks(linksItem)?.FindAll((SharingLinkInfo linkInfo) => linkInfo.LinkKind == type);
	}

	internal SharingLinkKind GetCurrentLink(SPListItem linksItem)
	{
		if (linksItem == null)
		{
			return SharingLinkKind.Uninitialized;
		}
		object obj = linksItem[FieldIds.CurrentLink];
		if (obj == null)
		{
			return SharingLinkKind.Uninitialized;
		}
		return (SharingLinkKind)obj;
	}

	private bool AddSharingLinksItem(Guid sharingDocId, SharingLinkKind currentLinkKind, List<SharingLinkInfo> sharingLinks)
	{
		if (sharingDocId == Guid.Empty)
		{
			return false;
		}
		SPListItem sPListItem = null;
		try
		{
			ULS.SendTraceTag(8201795u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Adding a sharing link entry for document {0}", sharingDocId.ToString());
			sPListItem = sharingLinksList.Items.Add();
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(8201796u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception while trying to add a sharing link entry in the sharing links list. {0}", ex);
		}
		if (sPListItem == null)
		{
			ULS.SendTraceTag(8201797u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "The sharing links list is null or the item wasn't added. {0}", webForList.Url);
			return false;
		}
		if (!SetFieldValuesForSharingLinksItem(sPListItem, sharingDocId, currentLinkKind, sharingLinks))
		{
			ULS.SendTraceTag(8201798u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "Failed to set field values for a sharing link entry in the sharing links list. DocId: {0}, LinkKind: {1}, Links: {2}", sharingDocId.ToString(), currentLinkKind.ToString(), (sharingLinks != null) ? sharingLinks.ToArray().ToString() : "N/A");
			return false;
		}
		try
		{
			sPListItem.SystemUpdate();
		}
		catch (SPException ex2)
		{
			ULS.SendTraceTag(8201799u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.High, "Exception while trying to commit changes for a sharing link entry in the sharing links list. {0}", ex2);
			return false;
		}
		return true;
	}

	private bool SetFieldValuesForSharingLinksItem(SPListItem sharingLinkItem, Guid sharingDocId, SharingLinkKind currentLinkKind, List<SharingLinkInfo> sharingLinks)
	{
		string text = string.Empty;
		try
		{
			JavaScriptSerializer javaScriptSerializer = new JavaScriptSerializer();
			text = javaScriptSerializer.Serialize(sharingLinks);
			if (sharingLinkItem[FieldIds.SharingDocId] == null)
			{
				sharingLinkItem[FieldIds.SharingDocId] = sharingDocId;
			}
			sharingLinkItem[FieldIds.CurrentLink] = (int)currentLinkKind;
			if (sharingLinks != null)
			{
				sharingLinkItem[FieldIds.AvailableLinks] = text;
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(8201800u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Exception while trying to set fields a sharing link entry in the sharing links list [SharingDocId: {0}] [CurrentLink: {1}] [AvailableLinks: {2}] : {3}", sharingDocId, currentLinkKind.ToString(), text, ex);
		}
		return true;
	}
}
