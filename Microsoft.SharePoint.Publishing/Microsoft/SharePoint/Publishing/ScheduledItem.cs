using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing;

/// <summary>Provides a wrapper that includes scheduling-specific behavior for items in the <see cref="T:Microsoft.SharePoint.SPListItem" /> class.</summary>
[ClientCallableType(ServerTypeId = "E4353749-4AA8-438c-8A8D-AC8052B60449", ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ScheduledItem
{
	private bool isUtcListItem;

	private SPListItem listItem;

	internal static readonly DateTime NeverEndDate = new DateTime(2050, 1, 1, 0, 0, 0, DateTimeKind.Utc);

	internal static readonly DateTime ImmediateDate = new DateTime(1900, 1, 1, 0, 0, 0, DateTimeKind.Utc);

	/// <summary>Gets or sets the Coordinated Universal Time (UTC) at which this <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> class ends and is no longer visible on the published site.</summary>
	/// <returns>The Coordinated Universal Time (UTC) at which this <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> class ends and is no longer visible on the published site. </returns>
	/// <exception cref="System.ArgumentNullException">This value cannot be set to null.</exception>
	/// <exception cref="System.UnauthorizedAccessException">The current user does not have sufficient permissions to perform this action.</exception>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public DateTime EndDate
	{
		get
		{
			if (ListItem[FieldId.ExpiryDate] != null)
			{
				return GetUtcDate(ListItem, FieldId.ExpiryDate);
			}
			return NeverEndDate;
		}
		set
		{
			CommonUtilities.ConfirmNotNull(value, "value");
			if (IsNeverEndDate(value))
			{
				ListItem[FieldId.ExpiryDate] = null;
			}
			else
			{
				ListItem[FieldId.ExpiryDate] = SetUtcDate(ListItem, value);
			}
		}
	}

	/// <summary>Gets the underlying <see cref="T:Microsoft.SharePoint.SPListItem" /> object that is wrapped by the <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> object. </summary>
	/// <returns>The underlying <see cref="T:Microsoft.SharePoint.SPListItem" /> that is wrapped by the <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" />.</returns>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public SPListItem ListItem => listItem;

	/// <summary>Gets the PublishingWeb object that contains this <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> object.</summary>
	/// <returns>The PublishingWeb that contains this <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> object. If the user does not have permissions to the parent PublishingWeb, this property returns null.</returns>
	public PublishingWeb PublishingWeb => PublishingWeb.GetPublishingWeb(ListItem.ParentList.ParentWeb);

	/// <summary>Gets or sets the Coordinated Universal Time (UTC) at which this <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> object becomes a visible part of the published Web site.</summary>
	/// <returns>The Coordinated Universal Time (UTC) at which this <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> becomes a visible part of the published Web site.</returns>
	/// <exception cref="System.ArgumentNullException">The parameter cannot contain a null value.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">The current user does not have sufficient permissions to perform this action.</exception>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public DateTime StartDate
	{
		get
		{
			if (ListItem[FieldId.StartDate] != null)
			{
				return GetUtcDate(ListItem, FieldId.StartDate);
			}
			return ImmediateDate;
		}
		set
		{
			CommonUtilities.ConfirmNotNull(value, "value");
			if (IsImmediateStartDate(value))
			{
				ListItem[FieldId.StartDate] = null;
			}
			else
			{
				ListItem[FieldId.StartDate] = SetUtcDate(ListItem, value);
			}
		}
	}

	internal bool IsUtcListItem => isUtcListItem;

	private ScheduledItem()
	{
	}

	internal ScheduledItem(SPListItem listItem, bool usedUtcQuery)
	{
		CommonUtilities.ConfirmNotNull(listItem, "listItem");
		this.listItem = listItem;
		isUtcListItem = usedUtcQuery;
	}

	/// <summary>Retrieves an instance of the <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> class that wraps the specified <see cref="T:Microsoft.SharePoint.SPListItem" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> instance that wraps the specified SPListItem. </returns>
	/// <param name="sourceListItem">The SPListItem to wrap in a <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> instance.</param>
	/// <exception cref="System.ArgumentException">Invalid <see cref="T:Microsoft.SharePoint.SPListItem" />. The SPListItem provided is not compatible with a <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" />. This indicates that the SPListItem is either not part of a document library that supports scheduling, or does not have start and end dates, which are required for scheduling.</exception>
	/// <exception cref="System.ArgumentNullException">The <paramref name="sourceListItem" /> parameter cannot be null.</exception>
	public static ScheduledItem GetScheduledItem(SPListItem sourceListItem)
	{
		CommonUtilities.ConfirmNotNull(sourceListItem, "sourceListItem");
		ScheduledItem scheduledItemNoThrow = GetScheduledItemNoThrow(sourceListItem);
		if (scheduledItemNoThrow == null)
		{
			throw new ArgumentException(Microsoft.SharePoint.Publishing.Internal.Resources.GetString("ErrorInvalidListItemForScheduling"));
		}
		return scheduledItemNoThrow;
	}

	internal static ScheduledItem GetScheduledItemNoThrow(SPListItem sourceListItem)
	{
		ScheduledItem result = null;
		if (sourceListItem != null && IsScheduledItem(sourceListItem))
		{
			result = new ScheduledItem(sourceListItem, usedUtcQuery: false);
		}
		return result;
	}

	/// <summary>Confirms that a <see cref="T:Microsoft.SharePoint.SPListItem" /> item is a valid instance of the <see cref="T:Microsoft.SharePoint.Publishing.ScheduledItem" /> class.</summary>
	/// <returns>true if the SPListItem is a ScheduledItem; otherwise, false.</returns>
	/// <param name="sourceListItem">
	///   <see cref="T:Microsoft.SharePoint.SPListItem" /> to check for validity.</param>
	/// <exception cref="System.ArgumentNullException">The <paramref name="sourceListItem" /> parameter cannot be null.</exception>
	public static bool IsScheduledItem(SPListItem sourceListItem)
	{
		CommonUtilities.ConfirmNotNull(sourceListItem, "sourceListItem");
		CommonUtilities.ConfirmNotNull(sourceListItem.ParentList, "sourceListItem.ParentList");
		CommonUtilities.ConfirmNotNull(sourceListItem.Fields, "sourceListItem.Fields");
		SPField sPField = null;
		SPField sPField2 = null;
		try
		{
			sPField = sourceListItem.Fields[FieldId.StartDate];
			sPField2 = sourceListItem.Fields[FieldId.ExpiryDate];
		}
		catch (ArgumentException)
		{
		}
		if (sPField != null && sPField2 != null)
		{
			return GetIsSchedulingEnabledOnList(sourceListItem.ParentList);
		}
		return false;
	}

	/// <summary>Schedules an instance of the <see cref="T:Microsoft.SharePoint.SPListItem" /> class to be automatically approved (start) and to be unpublished (end) on specified dates.</summary>
	/// <exception cref="Microsoft.SharePoint.SPException">You can schedule documents only in a minor version-enabled list.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">You can schedule documents only in a list that has content approval enabled.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">The current user does not have sufficient permissions to perform this action.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">Scheduling a start date for a currently approved item is not supported. Items must be in the minor/draft state.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">Scheduling is not supported in this content database. Use Approve or Unpublish instead.</exception>
	public void Schedule()
	{
		Schedule(string.Empty);
	}

	/// <summary>Schedules an SPListItem object to automatically be approved (start) and be unpublished (end) on specified dates.</summary>
	/// <param name="approvalComment">Comments to be set when the SPListItem is approved if the <see cref="P:Microsoft.SharePoint.Publishing.ScheduledItem.StartDate" /> is in the future.</param>
	/// <exception cref="Microsoft.SharePoint.SPException">You can schedule documents only in a minor version-enabled list.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">You can schedule documents only in a list with content approval enabled.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">The current user does not have sufficient permissions to perform this action.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">Scheduling a start date for a currently approved item is not supported. Items must be in the minor version state.</exception>
	/// <exception cref="Microsoft.SharePoint.SPException">Scheduling is not supported in this content database. Use Approve or Unpublish instead.</exception>
	[ClientCallable(ClientLibraryTargets = ClientLibraryTargets.NonRESTful)]
	public void Schedule(string approvalComment)
	{
		bool autoApproved = false;
		Schedule(setModerationStatus: true, allowApprove: true, approvalComment, out autoApproved);
	}

	internal void ApproveAndScheduleUnpublish(string approvalComment)
	{
		ApproveAndScheduleUnpublish(allowApprove: true, approvalComment);
	}

	internal static void DisableSchedulingOnList(SPList list)
	{
		if (GetIsSchedulingEnabledOnList(list))
		{
			list.CheckPermissions(SPBasePermissions.ViewListItems | SPBasePermissions.EditListItems | SPBasePermissions.ManageLists);
			Guid siteID = list.ParentWeb.Site.ID;
			Guid webID = list.ParentWeb.ID;
			Guid listID = list.ID;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite sPSite = new SPSite(siteID);
				SPWeb elevatedWeb = sPSite.OpenWeb(webID);
				try
				{
					CmsSecurityUtilities.RunWithAllowUnsafeUpdates(elevatedWeb, delegate
					{
						SPList list2 = elevatedWeb.Lists[listID];
						RemoveAllEndDateTimerJobs(list2);
						ApproveAllScheduledItems(list2);
					});
				}
				finally
				{
					if (elevatedWeb != null)
					{
						((IDisposable)elevatedWeb).Dispose();
					}
				}
			});
		}
		UnregisterSchedulingEventOnList(list);
	}

	private static void AddItemToListHash(Hashtable listHash, Guid listId, Guid itemId)
	{
		ArrayList arrayList = new ArrayList();
		arrayList.Add(itemId);
		listHash.Add(listId, arrayList);
	}

	private static void ScheduleDeployedItem(SPListItem listItem)
	{
		if (listItem.ModerationInformation.Status == SPModerationStatusType.Scheduled)
		{
			ScheduledItem scheduledItem = GetScheduledItem(listItem);
			scheduledItem.Schedule();
		}
		else if (listItem.ModerationInformation.Status == SPModerationStatusType.Approved)
		{
			ScheduledItem scheduledItem2 = GetScheduledItem(listItem);
			scheduledItem2.ScheduleUnpublish();
		}
	}

	/// <summary>Enables deployed list items to be visible based on a schedule.</summary>
	/// <param name="deployedSite">Site where the items are deployed.</param>
	/// <param name="startChangeToken">Time when the items will start being viewable.</param>
	/// <param name="endChangeToken">Time when the items will stop being viewable.</param>
	/// <param name="jobStatus">A string that describes the status of the job.</param>
	public static void EnableSchedulingOnDeployedItems(SPSite deployedSite, SPChangeToken startChangeToken, SPChangeToken endChangeToken, string jobStatus)
	{
		EnableSchedulingOnDeployedItems(deployedSite, startChangeToken, endChangeToken, jobStatus, null);
	}

	internal static void EnableSchedulingOnDeployedItems(SPSite deployedSite, SPChangeToken startChangeToken, SPChangeToken endChangeToken, string jobStatus, JobReportBase jobReport)
	{
		ULS.SendTraceTag(943154226u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Start: ScheduledItem.EnableSchedulingOnDeployedItems start token: '{0}' end token: '{1}'", (startChangeToken != null) ? startChangeToken.ToString() : "NULL", (endChangeToken != null) ? endChangeToken.ToString() : "NULL");
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: false, AllChangeTypes: false);
		sPChangeQuery.ChangeTokenEnd = endChangeToken;
		sPChangeQuery.Item = true;
		sPChangeQuery.Restore = true;
		sPChangeQuery.Add = true;
		sPChangeQuery.Delete = true;
		sPChangeQuery.SystemUpdate = true;
		sPChangeQuery.Move = true;
		sPChangeQuery.Rename = true;
		sPChangeQuery.Update = true;
		Hashtable hashtable = new Hashtable();
		bool jobReportNeedsUpdate = false;
		SPChangeToken changeTokenStart = startChangeToken;
		int num = 0;
		int num2 = 0;
		checked
		{
			do
			{
				num = 0;
				sPChangeQuery.ChangeTokenStart = changeTokenStart;
				SPChangeCollection changes = deployedSite.GetChanges(sPChangeQuery);
				foreach (SPChangeItem item in changes)
				{
					num++;
					changeTokenStart = item.ChangeToken;
					Guid guid = Guid.Empty;
					Guid guid2 = Guid.Empty;
					Guid guid3 = Guid.Empty;
					try
					{
						guid = item.WebId;
						guid2 = item.ListId;
						guid3 = item.UniqueId;
					}
					catch (NotSupportedException ex)
					{
						ULS.SendTraceTag(2394133u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ScheduledItem.EnableSchedulingOnDeployedItems(): Ignoring ChangeItem due to null values. WebId : {0} ListId : {1} ItemId : {2}. Exception : {3}", guid, guid2, guid3, ex);
						continue;
					}
					if (hashtable.Contains(guid))
					{
						Hashtable hashtable2 = (Hashtable)hashtable[guid];
						if (hashtable2.Contains(guid2))
						{
							((ArrayList)hashtable2[guid2]).Add(guid3);
						}
						else
						{
							AddItemToListHash(hashtable2, guid2, guid3);
						}
					}
					else
					{
						Hashtable hashtable3 = new Hashtable();
						AddItemToListHash(hashtable3, guid2, guid3);
						hashtable.Add(guid, hashtable3);
					}
				}
				num2 += num;
			}
			while (num > 0);
			ULS.SendTraceTag(1684092015u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ScheduledItem.EnableSchedulingOnDeployedItems(): Total item count: {0}", num2.ToString(CultureInfo.InvariantCulture));
			foreach (DictionaryEntry item2 in hashtable)
			{
				Guid webId = (Guid)item2.Key;
				Hashtable listHash = (Hashtable)item2.Value;
				ULS.SendWatsonOnExceptionTag(946305634u, ULSCat.msoulscat_CMS_ContentPropagation, "ScheduledItem.EnableSchedulingOnDeployedItems() error occurred while scheduling deployed items of a web", fRethrowException: false, delegate
				{
					SPWeb web = deployedSite.OpenWeb(webId);
					try
					{
						foreach (DictionaryEntry listKeyValuePair in listHash)
						{
							ULSCat msoulscat_CMS_ContentPropagation = ULSCat.msoulscat_CMS_ContentPropagation;
							TryBlock tryBlock = delegate
							{
								DictionaryEntry dictionaryEntry2 = listKeyValuePair;
								Guid uniqueID = (Guid)dictionaryEntry2.Key;
								DictionaryEntry dictionaryEntry3 = listKeyValuePair;
								ArrayList arrayList = (ArrayList)dictionaryEntry3.Value;
								SPList list = web.Lists[uniqueID];
								if (GetIsSchedulingEnabledOnList(list))
								{
									foreach (Guid itemId in arrayList)
									{
										ULSCat msoulscat_CMS_ContentPropagation2 = ULSCat.msoulscat_CMS_ContentPropagation;
										TryBlock tryBlock2 = delegate
										{
											SPListItem itemByUniqueId = list.GetItemByUniqueId(itemId);
											if (itemByUniqueId.FileSystemObjectType == SPFileSystemObjectType.File)
											{
												ULS.SendTraceTag(1684092016u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ScheduledItem.EnableSchedulingOnDeployedItems(): Schedule deployed item '{0}' in web '{1}'", itemByUniqueId.Url, web.ServerRelativeUrl);
												ScheduleDeployedItem(itemByUniqueId);
											}
										};
										ULS.SendWatsonOnExceptionTag(946305635u, msoulscat_CMS_ContentPropagation2, "ScheduledItem.EnableSchedulingOnDeployedItems() error occurred while scheduling a deployed item", fRethrowException: false, tryBlock2, delegate(Exception ex2)
										{
											if (ex2 is ArgumentException)
											{
												ULS.SendTraceTag(947288628u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "Scheduling is skipped for folder '{0}' from list '{1}' in web '{2}'. ", itemId, list.Title, web.ServerRelativeUrl);
											}
											else
											{
												ULS.SendTraceTag(946305636u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "An unexpected exception occurred while retrieving item '{0}' from list '{1}' in web '{2}'.  Scheduling of this deployed item has been skipped. Exception {3}", itemId, list.Title, web.ServerRelativeUrl, ex2.Message);
												if (jobReport != null)
												{
													string formattedString = Microsoft.SharePoint.Publishing.Internal.Resources.GetFormattedString("CDErrorGenericExceptionMessage", ex2.GetType().FullName, ex2.Message);
													string formattedString2 = Microsoft.SharePoint.Publishing.Internal.Resources.GetFormattedString("ErrorSchedulingDeployedItem", itemId, list.Title, web.ServerRelativeUrl);
													string recommendation = Microsoft.SharePoint.Publishing.Internal.Resources.GetString("ErrorSchedulingDeployedItemRecommendation");
													jobReport.AddReportMessage(MessageSeverity.Error, DateTime.UtcNow, jobStatus, formattedString2, formattedString, null, recommendation);
													jobReportNeedsUpdate = true;
												}
											}
										}, null);
									}
									return;
								}
								ULS.SendTraceTag(1684092017u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ScheduledItem.EnableSchedulingOnDeployedItems(): Skipping scheduling on non-scheduling list '{0}' in web '{1}'", list.Title, web.ServerRelativeUrl);
							};
							ULS.SendWatsonOnExceptionTag(946484090u, msoulscat_CMS_ContentPropagation, "ScheduledItem.EnableSchedulingOnDeployedItems() error occurred while scheduling deployed items of a list", fRethrowException: false, tryBlock, delegate(Exception ex2)
							{
								ULSCat msoulscat_CMS_ContentPropagation2 = ULSCat.msoulscat_CMS_ContentPropagation;
								object[] array = new object[3] { web.ServerRelativeUrl, null, null };
								DictionaryEntry dictionaryEntry2 = listKeyValuePair;
								array[1] = dictionaryEntry2.Key.ToString();
								array[2] = ex2.Message;
								ULS.SendTraceTag(946305637u, msoulscat_CMS_ContentPropagation2, ULSTraceLevel.Unexpected, "An unexpected exception occurred while retrieving a list in Web '{0}' with Guid '{1}'.  Scheduling of deployed items in that list has been skipped.  Exception {2}", array);
								if (jobReport != null)
								{
									string formattedString = Microsoft.SharePoint.Publishing.Internal.Resources.GetFormattedString("CDErrorGenericExceptionMessage", ex2.GetType().FullName, ex2.Message);
									object[] array2 = new object[2] { web.ServerRelativeUrl, null };
									DictionaryEntry dictionaryEntry3 = listKeyValuePair;
									array2[1] = dictionaryEntry3.Key.ToString();
									string formattedString2 = Microsoft.SharePoint.Publishing.Internal.Resources.GetFormattedString("ErrorSchedulingItemsInDeployedList", array2);
									string recommendation = Microsoft.SharePoint.Publishing.Internal.Resources.GetString("ErrorSchedulingDeployedItemRecommendation");
									jobReport.AddReportMessage(MessageSeverity.Error, DateTime.UtcNow, jobStatus, formattedString2, formattedString, null, recommendation);
									jobReportNeedsUpdate = true;
								}
							}, null);
						}
					}
					finally
					{
						if (web != null)
						{
							((IDisposable)web).Dispose();
						}
					}
				}, delegate(Exception ex2)
				{
					ULS.SendTraceTag(946305638u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "An unexpected exception occurred while retrieving a web with Guid '{0}'.  Scheduling of deployed items in that web has been skipped. Exception {1}", webId, ex2.Message);
					if (jobReport != null)
					{
						string formattedString = Microsoft.SharePoint.Publishing.Internal.Resources.GetFormattedString("CDErrorGenericExceptionMessage", ex2.GetType().FullName, ex2.Message);
						string formattedString2 = Microsoft.SharePoint.Publishing.Internal.Resources.GetFormattedString("ErrorSchedulingItemsInDeployedWeb", webId);
						string recommendation = Microsoft.SharePoint.Publishing.Internal.Resources.GetString("ErrorSchedulingDeployedItemRecommendation");
						jobReport.AddReportMessage(MessageSeverity.Error, DateTime.UtcNow, jobStatus, formattedString2, formattedString, null, recommendation);
						jobReportNeedsUpdate = true;
					}
				}, null);
			}
			if (jobReport != null && jobReportNeedsUpdate)
			{
				jobReport.Update();
			}
			ULS.SendTraceTag(943154230u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "End: ScheduledItem.EnableSchedulingOnDeployedItems");
		}
	}

	internal static bool GetCanListPropertiesSupportScheduling(SPList list)
	{
		if (list.EnableMinorVersions)
		{
			return list.EnableModeration;
		}
		return false;
	}

	internal static bool GetIsSchedulingEnabledOnList(SPList list)
	{
		if (GetCanListPropertiesSupportScheduling(list))
		{
			return GetIsSchedulingEventRegisteredOnList(list);
		}
		return false;
	}

	internal static bool GetIsSchedulingEventRegisteredOnList(SPList list)
	{
		SPEventReceiverDefinition itemUpdateEventReceiver;
		SPEventReceiverDefinition itemAddedEventReceiver;
		return GetSchedulingEventReceiversOnList(list, out itemUpdateEventReceiver, out itemAddedEventReceiver);
	}

	internal virtual void HandleScheduling()
	{
	}

	internal static bool IsImmediateStartDate(DateTime date)
	{
		return date == ImmediateDate;
	}

	internal static bool IsNeverEndDate(DateTime date)
	{
		return date == NeverEndDate;
	}

	internal static void RegisterSchedulingEventOnList(SPList list)
	{
		string title = list.Title;
		string serverRelativeUrl = list.ParentWeb.ServerRelativeUrl;
		if (!GetIsSchedulingEventRegisteredOnList(list))
		{
			Type typeFromHandle = typeof(ScheduledItemEventReceiver);
			string assembly = typeFromHandle.Assembly.FullName.ToString();
			string fullName = typeFromHandle.FullName;
			SPEventReceiverType type = SPEventReceiverType.ItemUpdating;
			SPEventReceiverType type2 = SPEventReceiverType.ItemAdded;
			SPEventReceiverDefinitionCollection eventReceivers = list.EventReceivers;
			SPEventReceiverDefinition sPEventReceiverDefinition = eventReceivers.Add();
			sPEventReceiverDefinition.Name = "Item Updating Event Handler For Scheduling";
			sPEventReceiverDefinition.Type = type;
			sPEventReceiverDefinition.Assembly = assembly;
			sPEventReceiverDefinition.Class = fullName;
			sPEventReceiverDefinition.Update();
			ULS.SendTraceTag(930046326u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Added ItemUpdating event handler for scheduling on list '{0}' in web '{1}'", title, serverRelativeUrl);
			SPEventReceiverDefinition sPEventReceiverDefinition2 = eventReceivers.Add();
			sPEventReceiverDefinition2.Name = "Item Added Event Handler For Scheduling";
			sPEventReceiverDefinition2.Type = type2;
			sPEventReceiverDefinition2.Assembly = assembly;
			sPEventReceiverDefinition2.Class = fullName;
			sPEventReceiverDefinition2.Update();
			ULS.SendTraceTag(930046327u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Added ItemAdded event handler for scheduling on list '{0}' in web '{1}'", title, serverRelativeUrl);
		}
		UpdateHiddenStateOfDateFields(list, hiddenValue: false);
	}

	internal void ResetWrappedListItem(SPListItem listItem, bool usedUtcQuery)
	{
		CommonUtilities.ConfirmNotNull(listItem, "listItem");
		this.listItem = listItem;
		isUtcListItem = usedUtcQuery;
	}

	internal void Schedule(bool setModerationStatus, bool allowApprove, string approvalComment, out bool autoApproved)
	{
		CmsSecurityUtilities.EnsureEvaluationNotExpired();
		autoApproved = false;
		DateTime startDate = StartDate;
		SPFile file = ListItem.File;
		if (file.Level == SPFileLevel.Checkout)
		{
			file.CheckIn("", SPCheckinType.MinorCheckIn);
		}
		if (startDate.CompareTo(DateTime.UtcNow) <= 0)
		{
			autoApproved = true;
			ApproveAndScheduleUnpublish(allowApprove, approvalComment);
			ULS.SendTraceTag(913322806u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ScheduledItem '{0}' approved immediately.", file.ServerRelativeUrl);
		}
		else
		{
			autoApproved = false;
			file.ScheduleStart(startDate, setModerationStatus, approvalComment);
			ULS.SendTraceTag(913322807u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "ScheduledItem '{0}' scheduled for future start date: {1} (UTC)", file.ServerRelativeUrl, startDate.ToShortDateString() + " " + startDate.ToShortTimeString());
		}
		HandleScheduling();
	}

	private void ApproveAndScheduleUnpublish(bool allowApprove, string approvalComment)
	{
		CmsSecurityUtilities.EnsureEvaluationNotExpired();
		SPFile file = ListItem.File;
		if (EndDate.CompareTo(DateTime.UtcNow) > 0)
		{
			ScheduleUnpublish();
			if (allowApprove)
			{
				file.Approve(approvalComment);
				ULS.SendTraceTag(913322809u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Scheduled approval completed for file: {0}", file.ServerRelativeUrl);
			}
		}
		else
		{
			ULSEvent.eventCmsSchedulingApprovalSkippedHistoricalEndDate_s.Send(file.ServerRelativeUrl);
			ULS.SendTraceTag(926443108u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Scheduled approval skipped for file: '{0}' because the end date is in the past.", file.ServerRelativeUrl);
		}
	}

	private static void ApproveAllScheduledItems(SPList list)
	{
		CmsSecurityUtilities.EnsureEvaluationNotExpired();
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(list, delegate(SPListItem item)
		{
			if (item.ModerationInformation.Status == SPModerationStatusType.Scheduled)
			{
				item.File.Approve(string.Empty);
			}
		}, (SPListItem item, Exception e) => true);
	}

	private DateTime SetUtcDate(SPListItem listItem, DateTime date)
	{
		return ConvertDateToLocalTime(date, listItem.Web, isUtcListItem);
	}

	internal static DateTime ConvertDateToLocalTime(DateTime date, SPWeb contextWeb, bool isUtcListItem)
	{
		if (date.Kind != DateTimeKind.Local && date.Kind == DateTimeKind.Utc && !isUtcListItem)
		{
			date = CommonUtilities.GetContextRegionalSettings(contextWeb).TimeZone.UTCToLocalTime(date);
			date = DateTime.SpecifyKind(date, DateTimeKind.Local);
		}
		return date;
	}

	private DateTime GetUtcDate(SPListItem listItem, Guid fieldId)
	{
		DateTime date = (DateTime)listItem[fieldId];
		return ConvertDateToUtc(date, listItem.Web, isUtcListItem);
	}

	internal static DateTime ConvertDateToUtc(DateTime date, SPWeb contextWeb, bool isUtcListItem)
	{
		if (date.Kind != DateTimeKind.Utc && (date.Kind == DateTimeKind.Local || !isUtcListItem))
		{
			date = CommonUtilities.GetContextRegionalSettings(contextWeb).TimeZone.LocalTimeToUTC(date);
			date = DateTime.SpecifyKind(date, DateTimeKind.Utc);
		}
		return date;
	}

	private static void RemoveAllEndDateTimerJobs(SPList list)
	{
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(list, delegate(SPListItem item)
		{
			DateTime date = NeverEndDate;
			SPWeb sPWeb = null;
			if (item.Level == SPFileLevel.Published)
			{
				ScheduledItem scheduledItem = GetScheduledItem(item);
				date = scheduledItem.EndDate;
			}
			else
			{
				sPWeb = item.Web;
				ScheduledItemVersion latestMajorVersionScheduledItem = CommonUtilities.GetLatestMajorVersionScheduledItem(GetScheduledItem(item), sPWeb);
				if (latestMajorVersionScheduledItem != null)
				{
					date = latestMajorVersionScheduledItem.EndDate;
				}
			}
			if (!IsNeverEndDate(date))
			{
				item.File.ScheduleEnd(DateTime.MaxValue);
			}
		}, (SPListItem item, Exception e) => true);
	}

	private void ScheduleUnpublish()
	{
		SPFile file = ListItem.File;
		DateTime endDate = EndDate;
		if (IsNeverEndDate(endDate))
		{
			file.ScheduleEnd(DateTime.MaxValue);
			return;
		}
		file.ScheduleEnd(endDate);
		ULS.SendTraceTag(913322808u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ScheduledItem '{0}' scheduled for future end date: {1} (UTC)", file.ServerRelativeUrl, endDate.ToShortDateString() + " " + endDate.ToShortTimeString());
	}

	private static bool GetSchedulingEventReceiversOnList(SPList list, out SPEventReceiverDefinition itemUpdateEventReceiver, out SPEventReceiverDefinition itemAddedEventReceiver)
	{
		Type typeFromHandle = typeof(ScheduledItemEventReceiver);
		string[] array = typeFromHandle.Assembly.FullName.Split(',');
		string fullName = typeFromHandle.FullName;
		SPEventReceiverType sPEventReceiverType = SPEventReceiverType.ItemUpdating;
		SPEventReceiverType sPEventReceiverType2 = SPEventReceiverType.ItemAdded;
		SPEventReceiverDefinitionCollection eventReceivers = list.EventReceivers;
		bool flag = false;
		bool flag2 = false;
		itemUpdateEventReceiver = null;
		itemAddedEventReceiver = null;
		foreach (SPEventReceiverDefinition item in eventReceivers)
		{
			if ((array.Length != 4 || (item.Assembly.StartsWith(array[0] + ",", StringComparison.Ordinal) && item.Assembly.EndsWith("," + array[3], StringComparison.Ordinal))) && string.Compare(item.Class, fullName, StringComparison.Ordinal) == 0)
			{
				if (item.Type == sPEventReceiverType)
				{
					itemUpdateEventReceiver = item;
					flag = true;
				}
				else if (item.Type == sPEventReceiverType2)
				{
					itemAddedEventReceiver = item;
					flag2 = true;
				}
				if (flag && flag2)
				{
					break;
				}
			}
		}
		if (flag)
		{
			return flag2;
		}
		return false;
	}

	private static void UnregisterSchedulingEventOnList(SPList list)
	{
		string title = list.Title;
		string serverRelativeUrl = list.ParentWeb.ServerRelativeUrl;
		UpdateHiddenStateOfDateFields(list, hiddenValue: true);
		SPEventReceiverDefinition itemUpdateEventReceiver = null;
		SPEventReceiverDefinition itemAddedEventReceiver = null;
		if (GetSchedulingEventReceiversOnList(list, out itemUpdateEventReceiver, out itemAddedEventReceiver))
		{
			if (itemUpdateEventReceiver != null)
			{
				itemUpdateEventReceiver.Delete();
				ULS.SendTraceTag(930046328u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Removed ItemUpdating event handler for scheduling on list '{0}' in web '{1}'", title, serverRelativeUrl);
			}
			if (itemAddedEventReceiver != null)
			{
				itemAddedEventReceiver.Delete();
				ULS.SendTraceTag(930046329u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Medium, "Removed ItemAdded event handler for scheduling on list '{0}' in web '{1}'", title, serverRelativeUrl);
			}
		}
	}

	internal static void UpdateHiddenStateOfDateFields(SPList list, bool hiddenValue)
	{
		SPView defaultView = list.DefaultView;
		SPViewFieldCollection viewFields = defaultView.ViewFields;
		bool flag = false;
		flag |= UpdateHiddenStateOfField(list, hiddenValue, FieldId.StartDate, viewFields);
		if (flag | UpdateHiddenStateOfField(list, hiddenValue, FieldId.ExpiryDate, viewFields))
		{
			defaultView.Update();
		}
		ULS.SendTraceTag(930046330u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Updated start and end date SPField.Hidden values to '{0}' on list '{1}'.", hiddenValue.ToString(), list.Title);
	}

	private static bool UpdateHiddenStateOfField(SPList list, bool hiddenValue, Guid fieldId, SPViewFieldCollection defaultViewFields)
	{
		bool result = false;
		try
		{
			SPField sPField = list.Fields[fieldId];
			if (sPField.Hidden != hiddenValue)
			{
				sPField.Hidden = hiddenValue;
				sPField.Update();
			}
			bool flag = defaultViewFields.Exists(sPField.InternalName);
			if (hiddenValue && flag)
			{
				defaultViewFields.Delete(sPField);
				result = true;
			}
			else if (!hiddenValue && !flag)
			{
				defaultViewFields.Add(sPField);
				result = true;
			}
		}
		catch (ArgumentException)
		{
			ULS.SendTraceTag(930046512u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Verbose, "Unable to find field with ID '{0}' on list '{1}' for Hidden value update .", fieldId.ToString(), list.Title);
		}
		return result;
	}
}
