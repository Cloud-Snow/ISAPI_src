using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.InformationPolicy;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Discovery;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.Preservation;

internal class PreservationSiteEventReceiver : SPItemEventReceiver
{
	private enum ContentTypeHandler
	{
		Blog,
		Wiki,
		Page,
		Document,
		Other
	}

	internal const string ReceiverName = "PreservationSiteEventReceiver";

	private const string CreatedDateFieldId = "Created_x0020_Date";

	private const string ModifiedDateFieldId = "Last_x0020_Modified";

	private const int ListTemplateType = 1310;

	private const string MKEY_DocStoreVersion = "vti_docstoreversion";

	private const string AuthHeaderKey = "WWW-Authenticate";

	private const char AuthHeaderSplitChar = ',';

	private const string BasicAuthKey = "BASIC";

	private const int RetentionDays = 30;

	private static bool isSpoMarker;

	private static readonly string RetentionSchedule = string.Format(CultureInfo.InvariantCulture, "<data>\r\n    <formula id=\"Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Formula.BuiltIn\">\r\n        <number>{0}</number>\r\n        <property>{1}</property>\r\n        <period>days</period>\r\n    </formula>\r\n    <action type=\"action\" id=\"Microsoft.Office.RecordsManagement.PolicyFeatures.Expiration.Action.Delete\" />\r\n</data>", new object[2]
	{
		30,
		DlcFieldInternalNames.PreservationDatePreserved
	});

	private static DateTime GetDateField(SPListItem item, string fieldInternalName)
	{
		DateTime result = DateTime.MaxValue;
		if (item != null && !DateTime.TryParse((string)item[fieldInternalName], out result))
		{
			result = DateTime.MaxValue;
		}
		return result;
	}

	internal static DateTime GetCreatedDate(SPListItem item)
	{
		return GetDateField(item, "Created_x0020_Date");
	}

	internal static DateTime GetModifiedDate(SPListItem item)
	{
		return GetDateField(item, "Last_x0020_Modified");
	}

	private static DateTime GetItemDateTimeProperty(SPListItem item, Guid fieldId)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (!item.Fields.Contains(fieldId))
		{
			return DateTime.MinValue;
		}
		return (DateTime)item[fieldId];
	}

	private static DateTime GetItemModified(SPListItem item)
	{
		return GetItemDateTimeProperty(item, SPBuiltInFieldId.Modified);
	}

	private static DateTime GetItemModifiedInUTC(SPListItem item)
	{
		DateTime dateTime = GetItemDateTimeProperty(item, SPBuiltInFieldId.Modified);
		if (!DateTime.Equals(dateTime, DateTime.MinValue))
		{
			dateTime = item.Web.RegionalSettings.TimeZone.LocalTimeToUTC(dateTime);
		}
		return dateTime;
	}

	public override void ItemAdding(SPItemEventProperties properties)
	{
		base.ItemAdding(properties);
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (properties.ListItem == null)
		{
			HandleCopyOnWrite(properties, deleteItemEvent: false, deleteAttachmentEvent: false);
		}
	}

	public override void ItemDeleting(SPItemEventProperties properties)
	{
		base.ItemDeleting(properties);
		HandleCopyOnWrite(properties, deleteItemEvent: true, deleteAttachmentEvent: false);
	}

	public override void ItemUpdating(SPItemEventProperties properties)
	{
		base.ItemUpdating(properties);
		HandleCopyOnWrite(properties, deleteItemEvent: false, deleteAttachmentEvent: false);
	}

	public override void ItemVersionDeleting(SPItemEventProperties properties)
	{
		base.ItemVersionDeleting(properties);
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("PreservationSiteEventReceiver");
		monitoredScopeWrapper.RunWithMonitoredScope(delegate
		{
			HoldSettings holdSettings = new HoldSettings(properties.Site);
			if (holdSettings.IsOnHold(properties.RelativeWebUrl, GetCreatedDate(properties.ListItem), GetModifiedDate(properties.ListItem)))
			{
				properties.Status = SPEventReceiverStatus.CancelWithError;
				properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.CannotDeleteVersionOfItemOnHold);
			}
		});
	}

	public override void ItemAttachmentDeleting(SPItemEventProperties properties)
	{
		base.ItemAttachmentDeleting(properties);
		HandleCopyOnWrite(properties, deleteItemEvent: false, deleteAttachmentEvent: true);
	}

	internal static bool IsPreservationList(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		string serverRelativeUrl = EcmCommonUrls.GetServerRelativeUrl(list.ParentWeb, EcmCommonUrls.Id.PreservationList);
		return StringComparer.OrdinalIgnoreCase.Compare(list.RootFolder.ServerRelativeUrl, serverRelativeUrl) == 0;
	}

	private static void RegisterRetentionForList(SPList list)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (!IsPreservationList(list))
		{
			throw new ArgumentException("list");
		}
		ListPolicySettings listPolicySettings = new ListPolicySettings(list);
		listPolicySettings.UseListPolicy = true;
		listPolicySettings.SetRetentionSchedule(list.RootFolder.ServerRelativeUrl, RetentionSchedule, string.Empty);
		listPolicySettings.Update();
	}

	internal static SPList EnsurePreservationList(SPWeb elevatedWeb)
	{
		using (new SPMonitoredScope("Ensuring preservation list for: " + elevatedWeb.Url))
		{
			return EnsurePreservationListCore(elevatedWeb);
		}
	}

	private static SPList EnsurePreservationListCore(SPWeb elevatedWeb)
	{
		string serverRelativeUrl = elevatedWeb.ServerRelativeUrl;
		if (!EcmCommonUrls.TryGetList(elevatedWeb, EcmCommonUrls.Id.PreservationList, out var list))
		{
			try
			{
				Guid uniqueID = elevatedWeb.Lists.Add(Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationListName), Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationListDesc), EcmCommonUrls.GetUrl(elevatedWeb, EcmCommonUrls.Id.PreservationList), DlcFeatureIds.Preservation.ToString(), 1310, "100");
				list = elevatedWeb.Lists[uniqueID];
				list.BreakRoleInheritance(copyRoleAssignments: false, clearSubscopes: true);
				RegisterRetentionForList(list);
			}
			catch
			{
				ULS.SendTraceTag(124866u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Preservation List creation failed in web: {0}", serverRelativeUrl);
				throw;
			}
		}
		return list;
	}

	private static void HandleCopyOnWrite(SPItemEventProperties properties, bool deleteItemEvent, bool deleteAttachmentEvent)
	{
		ULS.SendTraceTag(1974338u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Entered HandleCopyOnWrite for event {0}", properties.EventType);
		using (new SPMonitoredScope("PreservationSiteEventReceiver.HandleCopyOnWrite"))
		{
			HandleCopyOnWriteCore(properties, deleteItemEvent, deleteAttachmentEvent);
		}
	}

	private static void HandleCopyOnWriteCore(SPItemEventProperties properties, bool deleteItemEvent, bool deleteAttachmentEvent)
	{
		bool flag = false;
		if (Utility.IsInContentDeploymentContext())
		{
			ULS.SendTraceTag(1974339u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Event is in a Content Deployment context");
			return;
		}
		if (properties.ListId == Guid.Empty)
		{
			ULS.SendTraceTag(631046u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Skipping preservation processing...only items in lists can be preserved");
			return;
		}
		try
		{
			bool isOnHold = true;
			DateTime lastHoldAddedDate = DateTime.MaxValue;
			DateTime createdDate = GetCreatedDate(properties.ListItem);
			DateTime modifiedDate = GetModifiedDate(properties.ListItem);
			try
			{
				HoldSettings holdSettings = new HoldSettings(properties.Site);
				isOnHold = holdSettings.IsOnHold(properties.RelativeWebUrl, createdDate, modifiedDate, out lastHoldAddedDate);
			}
			catch (UnauthorizedAccessException)
			{
				ULS.SendTraceTag(2426695u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "UnauthorizedAccessException: Unable to load HoldSettings in current security context. Trying again elevated");
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					using SPSite site = new SPSite(properties.SiteId);
					HoldSettings holdSettings2 = new HoldSettings(site);
					isOnHold = holdSettings2.IsOnHold(properties.RelativeWebUrl, createdDate, modifiedDate, out lastHoldAddedDate);
				});
			}
			if (isOnHold)
			{
				SPListItem sPListItem = properties.ListItem;
				SPFile sPFile = null;
				if (sPListItem == null)
				{
					sPListItem = ResolveAttachmentParentListItem(properties);
					if (sPListItem != null)
					{
						if (properties.EventType != SPEventReceiverType.ItemAdding)
						{
							sPFile = CommonUtilities.GetFileFromUrl(SPUrlUtility.CombineUrl(properties.RelativeWebUrl, properties.BeforeUrl), properties.Web);
							if (properties.EventType == SPEventReceiverType.ItemDeleting)
							{
								deleteItemEvent = false;
								deleteAttachmentEvent = true;
							}
						}
					}
					else if (properties.List != null && properties.EventType == SPEventReceiverType.ItemDeleting)
					{
						string text = SPUrlUtility.CombineUrl(properties.RelativeWebUrl, properties.BeforeUrl);
						SPFolder folder = properties.Web.GetFolder(text);
						if (folder.Exists && folder.Files.Count + folder.SubFolders.Count > 0)
						{
							ULS.SendTraceTag(4216590u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Move or deletion attempt was prevented because the site is under eDiscovery hold and the object looks like a nonempty folder.  Object URL: {0}", text);
							properties.Status = SPEventReceiverStatus.CancelWithError;
							properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.DeleteFolderOnHoldError);
							return;
						}
					}
				}
				if (properties.EventType == SPEventReceiverType.ItemAttachmentDeleting)
				{
					string text2 = properties.BeforeUrl;
					if (!text2.StartsWith("/", StringComparison.Ordinal))
					{
						text2 = "/" + properties.BeforeUrl;
					}
					sPFile = CommonUtilities.GetFileFromUrl(text2, properties.Web);
				}
				if (sPListItem == null)
				{
					ULS.SendTraceTag(2359901u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Item is in a site on hold; however, skipping preservation processing because only items in lists can be preserved");
					return;
				}
				ULS.SendTraceTag(1974340u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Site is on hold, so we'll do some work");
				string text3;
				if (sPFile != null)
				{
					text3 = SPUrlUtility.CombineUrl(properties.RelativeWebUrl, properties.BeforeUrl);
					ULS.SendTraceTag(3716866u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Processing Attachment {0}", text3);
				}
				else if (SPBuiltInContentTypeId.Document.IsParentOf(sPListItem.ContentTypeId))
				{
					text3 = SPUrlUtility.CombineUrl(properties.RelativeWebUrl, (properties.AfterUrl == null) ? properties.BeforeUrl : properties.AfterUrl);
					ULS.SendTraceTag(1974341u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Processing Document ListItem {0}", text3);
				}
				else
				{
					text3 = sPListItem.Url;
					ULS.SendTraceTag(1974342u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Processing ListItem {0}", text3);
				}
				if (deleteItemEvent && sPListItem.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.Folder) && sPListItem.Folder.ItemCount > 0)
				{
					ULS.SendTraceTag(631047u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Folder deletion was prevented for folder {0}", text3);
					properties.Status = SPEventReceiverStatus.CancelWithError;
					properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.DeleteFolderOnHoldError);
					return;
				}
				if (IsPreservationList(sPListItem.ParentList))
				{
					ULS.SendTraceTag(1974343u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "{0} is in the preservation list", text3);
					bool flag2 = deleteItemEvent;
					if (!flag2)
					{
						object obj = sPListItem[SPBuiltInFieldId.owshiddenversion];
						if (obj != null && obj is int num)
						{
							flag2 = num > 1;
						}
					}
					if (flag2)
					{
						ULS.SendTraceTag(1078675u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.VerboseEx, "Cancelling event for item {0} because it is in the preservation library and the current web is on hold.", text3);
						properties.Status = SPEventReceiverStatus.CancelWithError;
						properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.eDiscovery_PreservationListDesc);
						return;
					}
				}
				if (IsItemEligibleForPreservation(sPListItem))
				{
					ULS.SendTraceTag(1974344u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "{0} is eligible for preservation", text3);
					if (properties.EventType == SPEventReceiverType.ItemUpdating)
					{
						properties.SetDoNotTrimVersions();
					}
					if (!ShouldExportToPreservation(sPListItem, sPFile, deleteItemEvent, deleteAttachmentEvent, lastHoldAddedDate, out var exportItem, out var exportAttachment))
					{
						ULS.SendTraceTag(525393u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.VerboseEx, "No need to export item {0}", text3);
						return;
					}
					ExportFile(properties, sPListItem, sPFile, exportItem, exportAttachment, deleteItemEvent);
				}
				else
				{
					ULS.SendTraceTag(313304u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Could not export item {0} because it is not eligible for expiration", text3);
				}
			}
			else
			{
				ULS.SendTraceTag(1644610u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "No need to export item because the web [{0}] is not on hold.", properties.RelativeWebUrl);
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(525394u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Unexpected, "Exception thrown when checking whether to export item {0}. Exception message:\"{1}\". StackTrace: {2}", properties.BeforeUrl, ex2.Message, ex2.StackTrace);
			flag = true;
		}
		if (flag)
		{
			ULS.SendTraceTag(525395u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Event [{0}] processing was prevented for item {1}", properties.EventType, properties.BeforeUrl);
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = Utility.GetResourceString(deleteItemEvent ? PolicyResourceManager.Ids.DeleteItemOnHoldError : PolicyResourceManager.Ids.UpdateItemOnHoldError);
		}
	}

	private static SPListItem ResolveAttachmentParentListItem(SPItemEventProperties properties)
	{
		if (string.IsNullOrEmpty(properties.BeforeUrl))
		{
			return null;
		}
		int num = properties.BeforeUrl.LastIndexOf('/');
		if (num <= 0)
		{
			return null;
		}
		int num2 = properties.BeforeUrl.LastIndexOf('/', num - 1) + 1;
		if (num2 <= 0)
		{
			return null;
		}
		string s = properties.BeforeUrl.Substring(num2, num - num2);
		if (!int.TryParse(s, out var result))
		{
			return null;
		}
		if (properties.List == null)
		{
			return null;
		}
		try
		{
			return properties.List.GetItemById(result);
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceTag(3716867u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Unable to retrieve item [{0]] from List [{1}].  {2}", result, properties.ListId, ex);
		}
		return null;
	}

	private static void ExportFile(SPItemEventProperties properties, SPListItem item, SPFile attachment, bool exportItem, bool exportAttachment, bool deleteEvent)
	{
		ULS.SendTraceTag(3716868u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Processing export to preservation list. exportItem: {0}; exportAttachment: {1}; deleteEvent: {2}", exportItem, exportAttachment, deleteEvent);
		CommonUtilities.RunWithElevatedSiteAndWebEx(properties.Site, properties.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
		{
			SPList preservationList = EnsurePreservationList(webElev);
			if (exportAttachment)
			{
				PreserveAttachment(item, attachment, preservationList);
			}
			if (exportItem)
			{
				ULS.SendTraceTag(124867u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Trying to export file to preservation list. Item url: {0}.", item.Url);
				if (isNewUserToken && properties.EventType == SPEventReceiverType.ItemUpdating && item.File != null && item.File.CheckOutType != SPFile.SPCheckOutType.None && Utility.HasCheckedInVersion(item.File))
				{
					SPFile fileFromUrl = CommonUtilities.GetFileFromUrl(item.File.ServerRelativeUrl, webElev);
					item = fileFromUrl.Item;
				}
				CopyToPreservationListCore(item, preservationList, deleteEvent);
			}
		});
	}

	private static bool ShouldExportToPreservation(SPListItem item, SPFile attachment, bool deleteItemEvent, bool deleteAttachmentEvent, DateTime lastHoldAddedDate, out bool exportItem, out bool exportAttachment)
	{
		exportItem = false;
		exportAttachment = false;
		if (item != null)
		{
			if (deleteItemEvent)
			{
				exportItem = true;
			}
			else
			{
				ULS.SendTraceTag(1974345u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "ShouldExportToPreservation: lastHoldAddedDate: {0}", lastHoldAddedDate.ToString());
				DateTime itemModifiedInUTC = GetItemModifiedInUTC(item);
				ULS.SendTraceTag(1974346u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Item [{0}]: modifiedDate: {1}", item.Url, itemModifiedInUTC.ToString());
				exportItem = itemModifiedInUTC <= lastHoldAddedDate;
			}
		}
		if (attachment != null)
		{
			if (deleteAttachmentEvent)
			{
				exportAttachment = true;
			}
			else
			{
				DateTime timeLastModified = attachment.TimeLastModified;
				ULS.SendTraceTag(3716869u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Attachment [{0}]: modifiedDate: {1}", attachment.ServerRelativeUrl, timeLastModified.ToString());
				exportAttachment = timeLastModified <= lastHoldAddedDate;
			}
		}
		bool result = exportItem | exportAttachment;
		ULS.SendTraceTag(1974347u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "shouldExport: {0}; exportItem: {1}; exportAttachment: {2}", result.ToString(), exportItem.ToString(), exportAttachment.ToString());
		return result;
	}

	internal static bool IsItemEligibleForPreservation(SPListItem item)
	{
		bool result = false;
		if (item != null)
		{
			ULS.SendTraceTag(1974348u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "{0} ContentTypeId: {1}", item.Url, item.ContentTypeId.ToString());
			if (item.FileSystemObjectType != SPFileSystemObjectType.Folder || item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.Discussion))
			{
				SPList parentList = item.ParentList;
				ULS.SendTraceTag(1974349u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "{0} parentList.Hidden: {1}   parentList.NoCrawl: {2}", item.Url, parentList.Hidden.ToString(), parentList.NoCrawl.ToString());
				if (!parentList.Hidden && !parentList.NoCrawl && !IsPreservationList(parentList))
				{
					result = true;
				}
			}
		}
		return result;
	}

	internal static void CopyToPreservationList(string itemUrl, SPListItem item, SPList preservationList)
	{
		using (new SPMonitoredScope("Copying item to preservation list: " + itemUrl))
		{
			CopyToPreservationListCore(item, preservationList, deleteEvent: true);
		}
	}

	private static void CopyToPreservationListCore(SPListItem item, SPList preservationList, bool deleteEvent)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		if (preservationList == null)
		{
			throw new ArgumentNullException("preservationList");
		}
		string empty = string.Empty;
		string text = string.Empty;
		SPFile sPFile = null;
		ContentTypeHandler contentTypeHandler = ContentTypeHandler.Other;
		bool mhtGenerated = false;
		if (item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.BasicPage) || item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.WebPartPage) || item.ContentTypeId.IsChildOf(ContentTypeId.Page))
		{
			contentTypeHandler = ContentTypeHandler.Page;
		}
		else if (item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.BlogPost))
		{
			contentTypeHandler = ContentTypeHandler.Blog;
		}
		else if (item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.WikiDocument))
		{
			contentTypeHandler = ContentTypeHandler.Wiki;
		}
		else if (item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.Document))
		{
			contentTypeHandler = ContentTypeHandler.Document;
		}
		DateTime itemModified = GetItemModified(item);
		string text4;
		switch (contentTypeHandler)
		{
		case ContentTypeHandler.Blog:
		case ContentTypeHandler.Wiki:
		case ContentTypeHandler.Page:
		{
			text4 = item.Url;
			if (contentTypeHandler == ContentTypeHandler.Page && !item.HasPublishedVersion)
			{
				break;
			}
			ULS.SendTraceTag(1974350u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "{0} : Generating .mht", item.Url);
			string text6 = "_" + item.UniqueId.ToString("N") + itemModified.ToString("s", CultureInfo.InvariantCulture).Replace(":", "-") + ".mht";
			int num3 = 128 - text6.Length;
			string validUrlName = Utility.GetValidUrlName(item.Title);
			text = ((validUrlName.Length > num3) ? validUrlName.Substring(0, 128 - text6.Length) : validUrlName) + text6;
			MhtExport mhtExport = new MhtExport();
			isSpoMarker = item.Web.Site.WebApplication.Farm.FeatureDefinitions[DlcFeatureIds.SPOMarker] != null;
			mhtExport.WebRequestInitiating += exporter_WebRequestInitiating;
			mhtExport.MhtLog += exporter_MhtLog;
			using (MemoryStream memoryStream2 = new MemoryStream())
			{
				string resourceLocation = ((contentTypeHandler != ContentTypeHandler.Blog) ? SPUrlUtility.CombineUrl(item.Web.Url, item.Url) : SPUrlUtility.CombineUrl(item.Web.Url, item.ParentList.Forms[PAGETYPE.PAGE_DISPLAYFORM].Url + "?ClientRender=FALSE&id=" + item.ID.ToString(CultureInfo.InvariantCulture)));
				byte[] array2 = null;
				try
				{
					array2 = mhtExport.BuildMhtmlFile(resourceLocation, includeLayouts: false, new Uri(UrlUtility.EnsureTrailingSlash(item.Web.Site.Url)));
				}
				catch (WebException ex)
				{
					if (ex.Response is HttpWebResponse { StatusCode: HttpStatusCode.Unauthorized } httpWebResponse)
					{
						string text7 = httpWebResponse.Headers["WWW-Authenticate"];
						if (!string.IsNullOrEmpty(text7))
						{
							string[] array3 = text7.Split(',');
							string[] array4 = array3;
							foreach (string text8 in array4)
							{
								if (text8.StartsWith("BASIC", StringComparison.OrdinalIgnoreCase))
								{
									ULS.SendTraceTag(2229720u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Page not preserved because web application uses basic authentication");
									return;
								}
							}
						}
					}
					ULS.SendTraceTag(4338693u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.High, "Fail to preserve page. Exception: {0}", ex.ToString());
					throw;
				}
				memoryStream2.Write(array2, 0, array2.Length);
				sPFile = SetPropertiesAndTryAddFile(text, preservationList, memoryStream2, item, empty, mhtGenerated, rethrowExceptions: false);
			}
			mhtGenerated = true;
			break;
		}
		case ContentTypeHandler.Document:
		{
			ULS.SendTraceTag(1974351u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "{0} : Processing as document", item.Url);
			SPFile file = item.File;
			if (file == null)
			{
				return;
			}
			text4 = file.ServerRelativeUrl;
			string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(file.Url);
			string extension = Path.GetExtension(file.Url);
			if (deleteEvent)
			{
				if (file.Versions.Count > 0)
				{
					ULS.SendTraceTag(1413531u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Preserving versions of [{0}].", text4);
					CopyVersionsToPreservationList(file.Versions, preservationList, fileNameWithoutExtension, extension, item.UniqueId);
				}
				else
				{
					ULS.SendTraceTag(1413532u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "No versions of [{0}] to preserve.", text4);
				}
			}
			using (Stream fileStream = file.OpenBinaryStream(SPOpenBinaryOptions.SkipVirusScan))
			{
				string text5 = '_' + item.UniqueId.ToString().ToUpperInvariant() + itemModified.ToString("s", CultureInfo.InvariantCulture).Replace(":", "-") + extension;
				int num2 = text5.Length + fileNameWithoutExtension.Length - 128;
				text = ((num2 < 0) ? fileNameWithoutExtension : fileNameWithoutExtension.Substring(0, fileNameWithoutExtension.Length - num2)) + text5;
				sPFile = SetPropertiesAndTryAddFile(text, preservationList, fileStream, item, empty, mhtGenerated, rethrowExceptions: false);
			}
			break;
		}
		default:
		{
			ULS.SendTraceTag(1974352u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "{0} : Processing as list item", item.Url);
			string text2 = "_" + item.UniqueId.ToString("N") + itemModified.ToString("s", CultureInfo.InvariantCulture).Replace(":", "-") + ".csv";
			int num = 128 - text2.Length;
			string text3;
			if (item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.Message))
			{
				text3 = SPUtility.GetUrlDirectory(item.Url);
				if (!string.IsNullOrEmpty(text3))
				{
					string[] array = text3.Split('/');
					if (array.Length > 0)
					{
						text3 = array[array.Length - 1];
					}
				}
			}
			else
			{
				text3 = Utility.GetValidUrlName(item.Title);
			}
			text3 = ((text3.Length > num) ? text3.Substring(0, 128 - text2.Length) : text3);
			text = text3 + text2;
			text4 = item.Url;
			if (deleteEvent)
			{
				PreserveAttachments(item, preservationList);
			}
			empty = GetSerializedMetadata(item);
			using (MemoryStream memoryStream = new MemoryStream())
			{
				StreamWriter streamWriter = new StreamWriter(memoryStream);
				streamWriter.Write(empty);
				streamWriter.Flush();
				sPFile = SetPropertiesAndTryAddFile(text, preservationList, memoryStream, item, empty, mhtGenerated, rethrowExceptions: false);
			}
			break;
		}
		}
		if (sPFile != null)
		{
			SetCreatedAndModifiedMetadata(item, sPFile);
			ULS.SendTraceTag(124868u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Copied item to preservation list. Original url: {0}, new file name: {1}.", text4, text);
		}
		else
		{
			ULS.SendTraceTag(1053889u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Item was not copied to preservation list, as this version is already preserved. Original url: {0}, new file name: {1}.", text4, text);
		}
	}

	private static void PreserveAttachments(SPListItem item, SPList preservationList)
	{
		foreach (string attachment in item.Attachments)
		{
			SPFile file = item.Web.GetFile(Path.Combine(item.Attachments.UrlPrefix, attachment));
			if (file.Exists)
			{
				PreserveAttachment(item, file, preservationList);
			}
		}
	}

	private static void PreserveAttachment(SPListItem item, SPFile file, SPList preservationList)
	{
		ULS.SendTraceTag(3716870u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Copying attachment to preservation list. attachmentURL: {0}", file.ServerRelativeUrl);
		string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(file.Url);
		string extension = Path.GetExtension(file.Url);
		DateTime timeLastModified = file.TimeLastModified;
		string text = '_' + item.UniqueId.ToString().ToUpperInvariant() + timeLastModified.ToString("s", CultureInfo.InvariantCulture).Replace(":", "-") + extension;
		int num = text.Length + fileNameWithoutExtension.Length - 128;
		string text2 = ((num < 0) ? fileNameWithoutExtension : fileNameWithoutExtension.Substring(0, fileNameWithoutExtension.Length - num)) + text;
		Hashtable hashtable = new Hashtable();
		hashtable[DlcFieldInternalNames.PreservationOriginalUrl] = file.ServerRelativeUrl;
		hashtable[DlcFieldInternalNames.PreservationVersion] = file.UIVersionLabel;
		if (preservationList.Fields.Contains(DlcFieldIds.PreservationOriginalListId))
		{
			hashtable[DlcFieldInternalNames.PreservationOriginalListId] = item.ParentList.ID.ToString();
		}
		hashtable[DlcFieldInternalNames.PreservationDatePreserved] = DateTime.UtcNow;
		SPFile sPFile = null;
		using (Stream fileStream = file.OpenBinaryStream(SPOpenBinaryOptions.SkipVirusScan))
		{
			sPFile = TryAddFile(text2, preservationList.RootFolder.Files, fileStream, hashtable, rethrowExceptions: false);
		}
		if (sPFile != null)
		{
			SPListItem item2 = sPFile.Item;
			item2[SPBuiltInFieldId.Created] = item2.Web.RegionalSettings.TimeZone.UTCToLocalTime(file.TimeCreated);
			item2[SPBuiltInFieldId.Author] = file.Author;
			item2[SPBuiltInFieldId.Modified] = item2.Web.RegionalSettings.TimeZone.UTCToLocalTime(file.TimeLastModified);
			item2[SPBuiltInFieldId.Editor] = file.ModifiedBy;
			using (EventReceiverUtility.GetDisabledEventFiringScope())
			{
				item2.UpdateOverwriteVersion();
			}
			ULS.SendTraceTag(3716871u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Copied file to preservation list. Original url: {0}, new file name: {1}.", file.ServerRelativeUrl, text2);
		}
		else
		{
			ULS.SendTraceTag(3716872u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Item has already been preserved. Original url: {0}, new file name: {1}.", file.ServerRelativeUrl, text2);
		}
	}

	private static void exporter_WebRequestInitiating(object sender, WebRequestEventArgs e)
	{
		e.WebRequest.UserAgent = e.WebRequest.UserAgent + " MS Search Robot";
		if (!isSpoMarker && !e.WebRequest.RequestUri.AbsolutePath.EndsWith("ScriptResource.axd", StringComparison.OrdinalIgnoreCase) && !e.WebRequest.RequestUri.AbsolutePath.EndsWith("WebResource.axd", StringComparison.OrdinalIgnoreCase))
		{
			e.WebRequest.Headers.Remove("X-FORMS_BASED_AUTH_ACCEPTED");
			e.WebRequest.Headers.Add("X-FORMS_BASED_AUTH_ACCEPTED", "f");
		}
	}

	private static void exporter_MhtLog(object sender, MhtLoggingEventArgs e)
	{
		ULS.SendTraceTag(level: e.LogLevel switch
		{
			LoggingLevel.High => ULSTraceLevel.High, 
			LoggingLevel.Medium => ULSTraceLevel.Medium, 
			LoggingLevel.Monitorable => ULSTraceLevel.Monitorable, 
			LoggingLevel.Unexpected => ULSTraceLevel.Unexpected, 
			LoggingLevel.Verbose => ULSTraceLevel.Verbose, 
			_ => ULSTraceLevel.Verbose, 
		}, tagID: 2446935u, categoryID: ULSCat.msoulscat_DLC_Discovery, output: e.LogMessage);
	}

	private static void CopyVersionsToPreservationList(SPFileVersionCollection versions, SPList preservationList, string fileBaseName, string fileExt, Guid uniqueId)
	{
		foreach (SPFileVersion version in versions)
		{
			string text = null;
			SPFile sPFile = null;
			using Stream fileStream = version.OpenBinaryStream();
			text = version.Url;
			DateTime dateTime = preservationList.ParentWeb.RegionalSettings.TimeZone.UTCToLocalTime(version.Created);
			string text2 = '_' + uniqueId.ToString().ToUpperInvariant() + dateTime.ToString("s", CultureInfo.InvariantCulture).Replace(":", "-") + fileExt;
			int num = text2.Length + fileBaseName.Length - 128;
			string text3 = ((num < 0) ? fileBaseName : fileBaseName.Substring(0, fileBaseName.Length - num)) + text2;
			Hashtable hashtable = new Hashtable();
			hashtable[DlcFieldInternalNames.PreservationOriginalUrl] = version.File.ServerRelativeUrl;
			hashtable[DlcFieldInternalNames.PreservationVersion] = version.VersionLabel;
			if (preservationList.Fields.Contains(DlcFieldIds.PreservationOriginalListId))
			{
				hashtable[DlcFieldInternalNames.PreservationOriginalListId] = version.File.Item.ParentList.ID.ToString();
			}
			hashtable[DlcFieldInternalNames.PreservationDatePreserved] = DateTime.UtcNow;
			sPFile = TryAddFile(text3, preservationList.RootFolder.Files, fileStream, hashtable, rethrowExceptions: false);
			if (sPFile != null)
			{
				SPListItem item = sPFile.Item;
				DateTime dateTime2 = item.Web.RegionalSettings.TimeZone.UTCToLocalTime(version.Created);
				item[SPBuiltInFieldId.Created] = dateTime2;
				item[SPBuiltInFieldId.Author] = version.CreatedBy;
				item[SPBuiltInFieldId.Modified] = dateTime2;
				item[SPBuiltInFieldId.Editor] = version.CreatedBy;
				using (EventReceiverUtility.GetDisabledEventFiringScope())
				{
					item.UpdateOverwriteVersion();
				}
				ULS.SendTraceTag(1413533u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Copied version to preservation list. Original url: {0}, new file name: {1}.", text, text3);
			}
			else
			{
				ULS.SendTraceTag(1413534u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Version was not copied to preservation list, as this version is already preserved. Original url: {0}, new file name: {1}.", text, text3);
			}
		}
	}

	private static SPFile SetPropertiesAndTryAddFile(string fileName, SPList preservationList, Stream fileStream, SPListItem item, string serializedMetadata, bool mhtGenerated, bool rethrowExceptions)
	{
		Hashtable hashtable = new Hashtable();
		if (!string.IsNullOrEmpty(serializedMetadata) && preservationList.Fields.Contains(DlcFieldIds.PreservationOriginalMetadata))
		{
			hashtable[DlcFieldInternalNames.PreservationOriginalMetadata] = serializedMetadata;
		}
		if (preservationList.Fields.Contains(DlcFieldIds.PreservationOriginalListId))
		{
			hashtable[DlcFieldInternalNames.PreservationOriginalListId] = item.ParentList.ID.ToString();
		}
		if (!mhtGenerated && preservationList.Fields.Contains(SPBuiltInFieldId._UIVersionString))
		{
			hashtable[DlcFieldInternalNames.PreservationVersion] = item[SPBuiltInFieldId._UIVersionString];
		}
		hashtable[DlcFieldInternalNames.PreservationOriginalUrl] = SPUrlUtility.CombineUrl(item.Web.ServerRelativeUrl, item.Url);
		hashtable[DlcFieldInternalNames.PreservationDatePreserved] = DateTime.UtcNow;
		return TryAddFile(fileName, preservationList.RootFolder.Files, fileStream, hashtable, rethrowExceptions);
	}

	private static SPFile TryAddFile(string fileName, SPFileCollection files, Stream fileStream, Hashtable properties, bool rethrowExceptions)
	{
		SPFile sPFile = null;
		try
		{
			sPFile = files.Add(fileName, fileStream, properties, overwrite: false);
		}
		catch (SPException ex)
		{
			sPFile = null;
			if (ex.ErrorCode != -2130575257)
			{
				ULS.SendTraceTag(4338695u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Error copying file \"{0}\" to preservation list.  Exception: {1}", fileName, ex.ToString());
				throw;
			}
			ULS.SendTraceTag(4338694u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Medium, "Error copying file \"{0}\" to preservation list because the file already exists.  Exception: {1}", fileName, ex.ToString());
			if (rethrowExceptions)
			{
				throw;
			}
		}
		return sPFile;
	}

	private static void SetCreatedAndModifiedMetadata(SPListItem item, SPFile newFile)
	{
		if (newFile.Item != null)
		{
			newFile.Item[SPBuiltInFieldId.Created] = (item.Fields.Contains(SPBuiltInFieldId.Created) ? item[SPBuiltInFieldId.Created] : ((object)DateTime.MinValue));
			newFile.Item[SPBuiltInFieldId.Author] = ((item.Fields.Contains(SPBuiltInFieldId.Author) && item.ParentList.ShowUser) ? item[SPBuiltInFieldId.Author] : item.Web.CurrentUser);
			newFile.Item[SPBuiltInFieldId.Modified] = (item.Fields.Contains(SPBuiltInFieldId.Modified) ? item[SPBuiltInFieldId.Modified] : ((object)DateTime.MinValue));
			newFile.Item[SPBuiltInFieldId.Editor] = ((item.Fields.Contains(SPBuiltInFieldId.Editor) && item.ParentList.ShowUser) ? item[SPBuiltInFieldId.Editor] : item.Web.CurrentUser);
			using (EventReceiverUtility.GetDisabledEventFiringScope())
			{
				newFile.Item.UpdateOverwriteVersion();
				return;
			}
		}
		throw new ArgumentNullException("newItem");
	}

	private static string GetSerializedMetadata(SPListItem item)
	{
		StringBuilder stringBuilder = new StringBuilder();
		StringBuilder stringBuilder2 = new StringBuilder();
		bool flag = true;
		foreach (SPField field in item.Fields)
		{
			if (flag)
			{
				flag = false;
			}
			else
			{
				stringBuilder.Append(',');
				stringBuilder2.Append(',');
			}
			stringBuilder.Append('"');
			stringBuilder.Append(field.InternalName.Replace("\"", "\"\""));
			stringBuilder.Append('"');
			stringBuilder2.Append('"');
			SPFieldType type = field.Type;
			if (type == SPFieldType.Lookup || type == SPFieldType.User)
			{
				if (item[field.Id] != null)
				{
					bool flag2 = false;
					if (item[field.Id] is string)
					{
						SPFieldLookup sPFieldLookup = field as SPFieldLookup;
						if (!sPFieldLookup.AllowMultipleValues)
						{
							try
							{
								SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue((string)item[field.Id]);
								if (sPFieldLookupValue.LookupValue != null)
								{
									stringBuilder2.Append(sPFieldLookupValue.LookupValue.Replace("\"", "\"\""));
								}
								flag2 = true;
							}
							catch (ArgumentException)
							{
							}
						}
					}
					if (!flag2)
					{
						stringBuilder2.Append(item[field.Id].ToString().Replace("\"", "\"\""));
					}
				}
			}
			else
			{
				try
				{
					stringBuilder2.Append((item[field.Id] == null) ? string.Empty : item[field.Id].ToString().Replace("\"", "\"\""));
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(2229721u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Could not get metadata value for field ID {0}", field.Id);
				}
			}
			stringBuilder2.Append('"');
		}
		stringBuilder.Append("\r\n");
		stringBuilder.Append(stringBuilder2.ToString());
		return stringBuilder.ToString();
	}
}
