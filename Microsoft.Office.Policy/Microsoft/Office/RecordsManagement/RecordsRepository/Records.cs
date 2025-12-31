using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using Microsoft.Office.DocumentManagement;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.Office.RecordsManagement.Holds;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.RecordsManagement.PolicyFeatures;
using Microsoft.Office.RecordsManagement.Preservation;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.Utilities.Security;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

public static class Records
{
	internal const string LockHoldersProperty = "ecm_ItemLockHolders";

	internal const string DeleteBlockHoldersProperty = "ecm_ItemDeleteBlockHolders";

	internal const string RecordDeclarationLockName = "ecm_InPlaceRecordLock";

	internal const string RestrictionsProperty = "ecm_RecordRestrictions";

	internal const string SiteRestrictionsProperty = "ecm_SiteRecordRestrictions";

	internal const string SiteManualDeclarationDefaultProperty = "ecm_SiteRecordDeclarationDefault";

	internal const string SiteDeclarationByProperty = "ecm_SiteRecordDeclarationBy";

	internal const string SiteUndeclarationByProperty = "ecm_SiteRecordUndeclarationBy";

	internal const string SiteCustomRecordsClassProperty = "ecm_SiteCustomRecordsClass";

	internal const string WebHasIPREnabled = "ecm_WebHasIPREnabled";

	internal const string ListHasLockingFieldsAndReceiversProperty = "ecm_ListReadyForLocking";

	internal const string ListHasIPRBlockDeleteProperty = "ecm_ListReadyForIPR";

	internal const string ListUseListSpecificProperty = "ecm_IPRListUseListSpecific";

	internal const string ListAllowManualDeclarationProperty = "ecm_AllowManualDeclaration";

	internal const string ListAutoDeclareRecordsProperty = "ecm_AutoDeclareRecords";

	internal const string ListHasAutoDeclareReceiversProperty = "ecm_ListAutoDeclareReceiversReadyForIPR";

	internal const string LockOverlayFilename = "lockoverlay.png";

	internal const string OfficialFileLinkOverlay = "linkoverlay.gif";

	internal const string RecordAuditEventDataTemplate = "<data><User>{0}</User></data>";

	internal const char CustomDeclarationClassDelimiter = '|';

	internal const string RecordCenterWebTemplateName = "OFFILE";

	public static void RegisterCustomCodeForRecordDeclaration(SPSite site, string assemblyName, string className)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		site.RootWeb.Properties["ecm_SiteCustomRecordsClass"] = assemblyName + '|' + className;
		site.RootWeb.Properties.Update();
	}

	internal static RecordOperationResult ExecuteCustomCodeForDeclaration(SPSite site, SPListItem item)
	{
		RecordOperationResult result = RecordOperationResult.CustomHandlerNotRun;
		object classForCustomRecordsCode = GetClassForCustomRecordsCode(site);
		if (classForCustomRecordsCode is IRecordDeclarationHandler recordDeclarationHandler)
		{
			result = recordDeclarationHandler.OnDeclare(item);
		}
		return result;
	}

	internal static RecordOperationResult ExecuteCustomCodeForUndeclaration(SPSite site, SPListItem item)
	{
		RecordOperationResult result = RecordOperationResult.CustomHandlerNotRun;
		object classForCustomRecordsCode = GetClassForCustomRecordsCode(site);
		if (classForCustomRecordsCode is IRecordUndeclarationHandler recordUndeclarationHandler)
		{
			result = recordUndeclarationHandler.OnUndeclare(item);
		}
		return result;
	}

	internal static object GetClassForCustomRecordsCode(SPSite site)
	{
		object result = null;
		string text = site.RootWeb.Properties["ecm_SiteCustomRecordsClass"];
		if (!string.IsNullOrEmpty(text))
		{
			string[] array = text.Split('|');
			string assemblyString = array[0];
			string name = array[1];
			Assembly assembly = Assembly.Load(assemblyString);
			Type type = assembly.GetType(name, throwOnError: true, ignoreCase: false);
			result = Activator.CreateInstance(type);
		}
		return result;
	}

	internal static bool IsRecordsDeclarationCustomized(SPSite site)
	{
		bool result = false;
		string value = site.RootWeb.Properties["ecm_SiteCustomRecordsClass"];
		if (!string.IsNullOrEmpty(value))
		{
			result = true;
		}
		return result;
	}

	public static void LockItem(SPListItem itemToLock, string lockName)
	{
		CommonUtilities.ConfirmNotNull(itemToLock, "itemToLock");
		SPWeb web = itemToLock.Web;
		SPList parentList = itemToLock.ParentList;
		SPSite site = web.Site;
		LockItem(itemToLock, lockName, parentList, web, site);
	}

	public static void LockItem(SPListItem itemToLock, string lockName, SPList parentList, SPWeb parentWeb, SPSite parentSite)
	{
		CommonUtilities.ConfirmNotNull(itemToLock, "itemToLock");
		CommonUtilities.ConfirmNotNull(parentList, "parentList");
		CommonUtilities.ConfirmNotNull(parentWeb, "parentWeb");
		CommonUtilities.ConfirmNotNull(parentSite, "parentSite");
		if (DoesUserHavePermissionsToLock(parentList))
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(itemToLock.Web.Site, itemToLock.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				SPListItem sPListItem = itemToLock;
				if (isNewUserToken)
				{
					sPListItem = CommonUtilities.GetListItemFromWeb(webElev, sPListItem.Url);
				}
				LockItemAsSystem(sPListItem, webElev, lockName);
			});
			return;
		}
		throw new UnauthorizedAccessException();
	}

	internal static void LockItemAsSystem(SPListItem itemToLock, SPWeb web, string lockName)
	{
		if (ItemLockParser.HasLock(itemToLock, lockName, "ecm_ItemLockHolders"))
		{
			return;
		}
		SPFile fileToLock = itemToLock.File;
		string itemUrl = itemToLock.Url;
		bool itemHasExistentFile = fileToLock != null && fileToLock.Exists;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(web, delegate
		{
			SPList parentList = itemToLock.ParentList;
			if (!GetBoolIprProperty(parentList, "ecm_ListReadyForLocking"))
			{
				ConfigureListForLockingAsSystem(parentList);
				itemToLock = CommonUtilities.GetListItemFromWeb(web, itemUrl);
			}
			if (IsLocked(itemToLock) && itemHasExistentFile && fileToLock.CheckOutType != SPFile.SPCheckOutType.None)
			{
				using (EventReceiverUtility.GetDisabledEventFiringScope())
				{
					fileToLock.UndoCheckOut();
				}
			}
			SetLockBitOnItem(itemToLock, lockName, addLock: true);
			ULS.SendTraceTag(926036577u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "LockItem: Updating lock bit on item {0}", itemUrl);
			try
			{
				itemToLock.IconOverlay = "lockoverlay.png";
			}
			catch (NotSupportedException)
			{
			}
			using (EventReceiverUtility.GetDisabledEventFiringScope())
			{
				itemToLock.SystemUpdate();
			}
			ULS.SendTraceTag(926036578u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "LockItem: Updated lock bit on item {0}", itemUrl);
			if (itemHasExistentFile)
			{
				SetCheckoutToSystemAccountIfApplicable(itemToLock, doCheckout: true);
			}
		});
		ULS.SendTraceTag(926036579u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "LockItem: Successfully locked item {0}", itemUrl);
	}

	internal static void ConfigureListForLockingAsSystem(SPList list)
	{
		if (!GetBoolIprProperty(list, "ecm_ListReadyForLocking"))
		{
			ULS.SendTraceTag(926036580u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "{0}", "LockItem: Adding Event Handlers");
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemUpdating, 1001);
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemUncheckingOut, 1002);
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemCheckingIn, 1003);
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemDeleting, 1004);
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemFileMoving, 1005);
			ULS.SendTraceTag(926036581u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "{0}", "LockItem: Event Handlers Added");
			SetBoolIprProperty(list, "ecm_ListReadyForLocking", value: true, updateNow: true);
		}
	}

	internal static void ConfigureListForBlockingDeletion(SPList list)
	{
		if (!GetBoolIprProperty(list, "ecm_ListReadyForIPR"))
		{
			ULS.SendTraceTag(926036588u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "{0}", "DeclareItem: Adding Event Handler");
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemDeleting, 1000);
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemFileMoving, 1000);
			Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(list, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemUpdating, 1000);
			ULS.SendTraceTag(926036589u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "{0}", "DeclareItem: Event Handler Added");
			SetBoolIprProperty(list, "ecm_ListReadyForIPR", value: true, updateNow: true);
		}
	}

	private static bool ConfigureListFieldsForIPR(SPList list)
	{
		return ConfigureListFieldsForIPRAndOverlay(list, provisionRecordsFields: true);
	}

	internal static bool ConfigureListFieldsForIPRAndOverlay(SPList list, bool provisionRecordsFields)
	{
		bool flag = false;
		if (!GetBoolIprProperty(list, "ecm_ListFieldsReadyForIPR"))
		{
			SPWeb parentWeb = list.ParentWeb;
			SPFieldCollection fields = list.Fields;
			SPFieldCollection availableFields = parentWeb.AvailableFields;
			SPField fieldToEnsure = availableFields[FieldId.IconOverlay];
			flag = EnsureListField(fields, fieldToEnsure);
			if (provisionRecordsFields)
			{
				SPField fieldToEnsure2 = availableFields[FieldId.DeclaredRecord];
				SPField fieldToEnsure3 = availableFields[FieldId.HoldRecordStatus];
				flag |= EnsureListField(fields, fieldToEnsure2);
				flag |= EnsureListField(fields, fieldToEnsure3);
				SetBoolIprProperty(list, "ecm_ListFieldsReadyForIPR", value: true, updateNow: true);
				SetWebIPREnabled(parentWeb);
			}
		}
		return flag;
	}

	internal static bool ConfigureListForIPR(SPList list)
	{
		return ConfigureListForIPR(list, updateList: true);
	}

	internal static bool ConfigureListForIPR(SPList list, bool updateList)
	{
		bool result = false;
		RecordRestrictions recordDefinitionForSite = GetRecordDefinitionForSite(list.ParentWeb.Site);
		if (isActiveRestriction(recordDefinitionForSite, RecordRestrictions.BlockDelete))
		{
			ConfigureListForBlockingDeletion(list);
		}
		if (isActiveRestriction(recordDefinitionForSite, RecordRestrictions.BlockEdit))
		{
			ConfigureListForLockingAsSystem(list);
		}
		if (updateList)
		{
			result = ConfigureListFieldsForIPR(list);
		}
		return result;
	}

	internal static void CleanUpListEventReceivers(SPList list)
	{
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(list, "ECM_RecordEventReceiver", SPEventReceiverType.ItemUpdating);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(list, "ECM_RecordEventReceiver", SPEventReceiverType.ItemUncheckingOut);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(list, "ECM_RecordEventReceiver", SPEventReceiverType.ItemCheckingIn);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(list, "ECM_RecordEventReceiver", SPEventReceiverType.ItemDeleting);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(list, "ECM_RecordEventReceiver", SPEventReceiverType.ItemFileMoving);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(list, "ECM_RecordEventReceiver", SPEventReceiverType.ItemAdded);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(list, "ECM_RecordEventReceiver", SPEventReceiverType.ItemCheckedIn);
		Microsoft.Office.DocumentManagement.CommonUtility.RemoveEventHandler(list, "ECM_RecordEventReceiver", SPEventReceiverType.ItemUpdated);
		SetBoolIprProperty(list, "ecm_ListReadyForLocking", value: false, updateNow: false);
		SetBoolIprProperty(list, "ecm_ListAutoDeclareReceiversReadyForIPR", value: false, updateNow: false);
		SetBoolIprProperty(list, "ecm_ListReadyForIPR", value: false, updateNow: true);
	}

	public static void ConfigureListForAutoDeclaration(SPList list, bool autoDeclare)
	{
		bool needUpdate = false;
		ConfigureListForAutoDeclarationCore(list, autoDeclare, updateNow: true, ref needUpdate);
	}

	internal static void ConfigureListForAutoDeclarationCore(SPList list, bool autoDeclare, bool updateNow, ref bool needUpdate)
	{
		bool flag = false;
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (autoDeclare != ListUsesAutoDeclaration(list))
		{
			if (autoDeclare)
			{
				SPWeb parentWeb = list.ParentWeb;
				AddAutoDeclareEventHandlers(list);
				if (ConfigureListForIPR(list))
				{
					list = Utility.GetListFromWeb(parentWeb, list.RootFolder.Url);
				}
				if (list.BaseType == SPBaseType.DocumentLibrary && !list.ForceCheckout)
				{
					list.ForceCheckout = true;
					flag = true;
				}
			}
			SetBoolIprPropertyCore(list, "ecm_AutoDeclareRecords", autoDeclare, updateNow: false, ref needUpdate);
		}
		if (updateNow && needUpdate)
		{
			list.RootFolder.Update();
			needUpdate = false;
		}
		if (flag)
		{
			list.Update();
		}
	}

	internal static void ConfigureListForAutoDeclarationCoreNoUpdate(SPList list)
	{
		CommonUtilities.ConfirmNotNull(list, "list");
		bool needUpdate = false;
		if (!ListUsesAutoDeclaration(list))
		{
			AddAutoDeclareEventHandlers(list);
			ConfigureListForIPR(list, updateList: false);
			SetBoolIprPropertyCore(list, "ecm_AutoDeclareRecords", true, updateNow: true, ref needUpdate);
		}
	}

	internal static void AddAutoDeclareEventHandlers(SPList list)
	{
		SPEventReceiverDefinitionCollection eventReceivers = list.EventReceivers;
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(eventReceivers, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemAdded, 1005, SPEventReceiverSynchronization.Synchronous);
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(eventReceivers, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemCheckedIn, 1006, SPEventReceiverSynchronization.Synchronous);
		Microsoft.Office.DocumentManagement.CommonUtility.AddEventHandler(eventReceivers, "ECM_RecordEventReceiver", typeof(HoldEventReceiver), SPEventReceiverType.ItemUpdated, 1007, SPEventReceiverSynchronization.Synchronous);
	}

	internal static bool ListUsesAutoDeclaration(SPList list)
	{
		return GetBoolIprProperty(list, "ecm_AutoDeclareRecords");
	}

	public static void UnlockItem(SPListItem itemToUnlock, string lockName)
	{
		CommonUtilities.ConfirmNotNull(itemToUnlock, "itemToUnlockNonElevated");
		SPList parentList = itemToUnlock.ParentList;
		if (DoesUserHavePermissionsToUnlock(parentList))
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(itemToUnlock.Web.Site, itemToUnlock.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				SPListItem itemToUnlock2 = itemToUnlock;
				if (isNewUserToken)
				{
					itemToUnlock2 = CommonUtilities.GetListItemFromWeb(webElev, itemToUnlock.Url);
				}
				UnlockItemAsSystem(itemToUnlock2, webElev, lockName, isCheckedOutToSystem: true);
			});
			return;
		}
		throw new UnauthorizedAccessException();
	}

	internal static bool UnlockItemAsSystem(SPListItem itemToUnlock, SPWeb web, string lockName, bool isCheckedOutToSystem)
	{
		bool stillLocked = false;
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			ULS.SendTraceTag(946549367u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "{0}", "UnlockItem: Disabled event firing");
			CmsSecurityUtilities.RunWithAllowUnsafeUpdates(web, delegate
			{
				if (IsLocked(itemToUnlock))
				{
					if (isCheckedOutToSystem && itemToUnlock.File != null && itemToUnlock.File.Exists && itemToUnlock.File.CheckOutType == SPFile.SPCheckOutType.None)
					{
						itemToUnlock.File.UndoCheckOut();
						itemToUnlock = CommonUtilities.GetListItemFromWeb(web, itemToUnlock.Url);
					}
					stillLocked = SetLockBitOnItem(itemToUnlock, lockName, addLock: false);
					ULS.SendTraceTag(926036583u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "UnlockItem: Updating lock bit on item {0}", itemToUnlock.Url);
					if (!stillLocked)
					{
						try
						{
							if (itemToUnlock.Properties.ContainsKey(Microsoft.Office.DocumentManagement.CommonUtility.StubPropertyKey))
							{
								itemToUnlock.IconOverlay = "linkoverlay.gif";
							}
							else
							{
								itemToUnlock.IconOverlay = null;
							}
						}
						catch (NotSupportedException)
						{
						}
					}
					itemToUnlock.SystemUpdate();
					ULS.SendTraceTag(926036584u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "UnlockItem: Updated lock bit on item {0}", itemToUnlock.Url);
					if (stillLocked && isCheckedOutToSystem)
					{
						itemToUnlock.File.CheckOut();
					}
				}
			});
		}
		ULS.SendTraceTag(926036585u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "{0}", "UnlockItem: Reenabled event firing");
		ULS.SendTraceTag(926036587u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UnlockItem: Successfully unlocked item {0}", itemToUnlock.Url);
		return stillLocked;
	}

	private static bool SetDeleteBlockBitOnItem(SPListItem item, string lockName, bool addLock)
	{
		bool flag = SetRestrictionBitOnItem(item, lockName, addLock, "ecm_ItemDeleteBlockHolders");
		SetDeleteBlockedStatus(item, flag);
		return flag;
	}

	private static bool SetLockBitOnItem(SPListItem item, string lockName, bool addLock)
	{
		bool flag = SetRestrictionBitOnItem(item, lockName, addLock, "ecm_ItemLockHolders");
		SetEditBlockedStatus(item, flag);
		return flag;
	}

	private static bool SetRestrictionBitOnItem(SPListItem item, string lockName, bool addLock, string propName)
	{
		object obj = item.Properties[propName];
		string text = SetRestrictionBitInObject(obj, lockName, addLock);
		item.Properties[propName] = text;
		return ItemLockParser.LockCount(text) > 0;
	}

	internal static string SetRestrictionBitInObject(object obj, string lockName, bool addLock)
	{
		string existingLocks = ((obj != null) ? obj.ToString() : string.Empty);
		if (addLock)
		{
			return ItemLockParser.AddLock(lockName, existingLocks);
		}
		return ItemLockParser.RemoveLock(lockName, existingLocks);
	}

	private static void SetCheckoutToSystemAccountIfApplicable(SPListItem item, bool doCheckout)
	{
		SPFile file = item.File;
		if (file == null)
		{
			return;
		}
		if (doCheckout)
		{
			if (file.CheckOutType == SPFile.SPCheckOutType.None)
			{
				string url = item.Url;
				int iD = item.ParentList.ParentWeb.CurrentUser.ID;
				file.CheckOut();
				ULS.SendTraceTag(875854181u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "SetCheckoutToSystemAccountIfApplicable: Checked file out to system: {0}.  Checked out to user ID: {1}, ", url, iD);
			}
			else if (!Utility.IsFileCheckedOutByUser(file, 1073741823))
			{
				throw new SPException();
			}
		}
		else
		{
			if (file.CheckOutType == SPFile.SPCheckOutType.None)
			{
				return;
			}
			try
			{
				if (Utility.IsFileCheckedOutByUser(file, 1073741823))
				{
					file.UndoCheckOut();
					ULS.SendTraceTag(875854182u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "SetCheckoutToSystemAccountIfApplicable: Discarded checkout to system: {0}. ", file.Url);
				}
			}
			catch (SPException ex)
			{
				ULS.SendTraceTag(875854185u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "An exception was thrown while attempting to undo a checkout of file {0}. Message = {1}, Stack = {2}", file.Url, ex.Message, ex.StackTrace);
			}
		}
	}

	internal static void SetHoldStatus(SPListItem item, bool value)
	{
		int holdAndRecordStatus = getHoldAndRecordStatus(item);
		if (value)
		{
			item[FieldId.HoldRecordStatus] = SetBit(holdAndRecordStatus, HoldAndRecordStatusMask.HoldMask);
		}
		else
		{
			item[FieldId.HoldRecordStatus] = ResetBit(holdAndRecordStatus, HoldAndRecordStatusMask.HoldMask);
		}
	}

	internal static void SetRecordStatus(SPListItem item, bool value)
	{
		int holdAndRecordStatus = getHoldAndRecordStatus(item);
		if (value)
		{
			item[FieldId.HoldRecordStatus] = SetBit(holdAndRecordStatus, HoldAndRecordStatusMask.RecordMask);
		}
		else
		{
			item[FieldId.HoldRecordStatus] = ResetBit(holdAndRecordStatus, HoldAndRecordStatusMask.RecordMask);
		}
	}

	internal static void SetDeleteBlockedStatus(SPListItem item, bool value)
	{
		int holdAndRecordStatus = getHoldAndRecordStatus(item);
		if (value)
		{
			item[FieldId.HoldRecordStatus] = SetBit(holdAndRecordStatus, HoldAndRecordStatusMask.DeleteBlockedMask);
		}
		else
		{
			item[FieldId.HoldRecordStatus] = ResetBit(holdAndRecordStatus, HoldAndRecordStatusMask.DeleteBlockedMask);
		}
	}

	internal static void SetEditBlockedStatus(SPListItem item, bool value)
	{
		int holdAndRecordStatus = getHoldAndRecordStatus(item);
		if (value)
		{
			item[FieldId.HoldRecordStatus] = SetBit(holdAndRecordStatus, HoldAndRecordStatusMask.EditBlockedMask);
		}
		else
		{
			item[FieldId.HoldRecordStatus] = ResetBit(holdAndRecordStatus, HoldAndRecordStatusMask.EditBlockedMask);
		}
	}

	internal static int SetBit(int currentStatus, HoldAndRecordStatusMask mask)
	{
		return currentStatus | (int)mask;
	}

	private static int ResetBit(int currentStatus, HoldAndRecordStatusMask mask)
	{
		return currentStatus & (int)(~mask);
	}

	public static void DeclareItemAsRecord(SPListItem itemToDeclare)
	{
		CommonUtilities.ConfirmNotNull(itemToDeclare, "itemToDeclare");
		DeclareItemAsRecord(itemToDeclare, isAutoDeclare: false);
	}

	internal static void DeclareItemAsRecord(SPListItem itemToDeclare, bool isAutoDeclare)
	{
		SPList parentList = itemToDeclare.ParentList;
		if (parentList != null && parentList.ParentWeb != null && parentList.ParentWeb.Site != null)
		{
			DeclareItemAsRecord(itemToDeclare, parentList.ParentWeb.CurrentUser, parentList, parentList.ParentWeb.Site.RootWeb, isAutoDeclare);
			return;
		}
		throw new SPException();
	}

	internal static void DeclareItemAsRecord(SPListItem itemToDeclareNonElevated, SPUser currentUser, SPList itemParentList, SPWeb rootWeb, bool isAutoDeclare)
	{
		RecordRestrictions restrictions = RecordRestrictions.BlockDelete | RecordRestrictions.BlockEdit;
		if (SPUtility.ValidateFormDigest() && (isAutoDeclare || DoesUserHavePermissionsAndRestrictionsToDeclare(itemParentList, rootWeb, out restrictions)))
		{
			if (IsRecord(itemToDeclareNonElevated))
			{
				throw new SPException(Utility.GetResourceString(PolicyResourceManager.Ids.InPlaceRecords_ErrorMessage_CantDeclareDeclaredFile));
			}
			CommonUtilities.RunWithElevatedSiteAndWebEx(itemToDeclareNonElevated.Web.Site, itemToDeclareNonElevated.Web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				SPListItem itemToDeclare = itemToDeclareNonElevated;
				if (isAutoDeclare)
				{
					restrictions = GetRecordDefinitionForSiteOnPropertyBag(siteElev.RootWeb.Properties);
				}
				if (isNewUserToken)
				{
					itemToDeclare = CommonUtilities.GetListItemFromWeb(webElev, itemToDeclareNonElevated.Url);
				}
				DeclareItemAsRecordAsSystem(itemToDeclare, webElev, restrictions, currentUser);
			});
			return;
		}
		throw new UnauthorizedAccessException();
	}

	internal static bool DeclareItemAsRecordAsSystem(SPListItem itemToDeclare, SPWeb web, RecordRestrictions restrictions, SPUser user)
	{
		web.AllowUnsafeUpdates = true;
		bool itemAlreadyLocked = false;
		bool listUpdated = false;
		CheckIfItemCanBeDeclaredRecord(itemToDeclare);
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			if (itemToDeclare.File != null && (itemToDeclare.File.CheckOutType != SPFile.SPCheckOutType.None || itemToDeclare.File.LockType != SPFile.SPLockType.None))
			{
				if (itemToDeclare.File.LockType != SPFile.SPLockType.None)
				{
					throw new ItemCannotBeDeclaredUndeclaredRecordException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionItemCannotBeDeclaredARecord));
				}
				if (!Utility.IsFileCheckedOutByUser(itemToDeclare.File, 1073741823))
				{
					SPUser fileCheckedOutByUser = Utility.GetFileCheckedOutByUser(itemToDeclare.File);
					ULS.SendTraceTag(1681405807u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "DeclareItem Error: Item cannot be declared since it is checked out to {0}", (fileCheckedOutByUser != null) ? fileCheckedOutByUser.LoginName : "Unknown user");
					throw new ItemCannotBeDeclaredUndeclaredRecordException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionItemCannotBeDeclaredARecord));
				}
				if (!Utility.HasCheckedInVersion(itemToDeclare.File))
				{
					ULS.SendTraceTag(2373850u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "DeclareItem Error: Item cannot be declared since it doesn't have a checked in version");
					throw new ItemCannotBeDeclaredUndeclaredRecordException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionItemCannotBeDeclaredARecord));
				}
				itemToDeclare.File.UndoCheckOut();
				itemAlreadyLocked = true;
				itemToDeclare = CommonUtilities.GetListItemFromWeb(web, itemToDeclare.Url);
			}
		}
		ULS.SendTraceTag(4208098u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Declaring item {0} as a record.", itemToDeclare.Url);
		RecordOperationResult recordOperationResult = ExecuteCustomCodeForDeclaration(web.Site, itemToDeclare);
		if (recordOperationResult == RecordOperationResult.CancelRecordProcessing)
		{
			return false;
		}
		SPList parentList = itemToDeclare.ParentList;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(web, delegate
		{
			if (isActiveRestriction(restrictions, RecordRestrictions.BlockDelete))
			{
				ConfigureListForBlockingDeletion(parentList);
			}
			bool flag = isActiveRestriction(restrictions, RecordRestrictions.BlockEdit);
			if (flag)
			{
				ConfigureListForLockingAsSystem(itemToDeclare.ParentList);
			}
			listUpdated = ConfigureListFieldsForIPR(parentList);
			if (listUpdated)
			{
				itemToDeclare = CommonUtilities.GetListItemFromWeb(web, itemToDeclare.Url);
			}
			SetRecordStatus(itemToDeclare, value: true);
			if (isActiveRestriction(restrictions, RecordRestrictions.BlockDelete))
			{
				BlockItemForDeletionAsSystem(itemToDeclare, "ecm_InPlaceRecordLock", blockItem: true, updateNow: false);
			}
			using (EventReceiverUtility.GetDisabledEventFiringScope())
			{
				itemToDeclare[FieldId.DeclaredRecord] = DateTime.Now;
				itemToDeclare.Properties["ecm_RecordRestrictions"] = restrictions.ToString();
				Expiration.OnScheduleChange(itemToDeclare, bUpdateItem: false);
				if (!flag)
				{
					ULS.SendTraceTag(926036590u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "DeclareItem: Updating Declare bit on item {0}", itemToDeclare.Url);
					itemToDeclare.SystemUpdate();
					ULS.SendTraceTag(926036591u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "DeclareItem: Updated Declare bit on item {0}, {1}", itemToDeclare.Url, itemToDeclare.Properties["ecm_RecordRestrictions"].ToString());
				}
				else
				{
					ULS.SendTraceTag(963851825u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "DeclareItem: Not updating declare bit on item yet because it will be locked.  Item: {0}", itemToDeclare.Url);
					LockItemAsSystem(itemToDeclare, web, "ecm_InPlaceRecordLock");
					ULS.SendTraceTag(963851826u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "DeclareItem: Item locked. Item: {0}", itemToDeclare.Url);
				}
				if (!flag && itemAlreadyLocked && itemToDeclare.File != null && itemToDeclare.File.CheckOutType == SPFile.SPCheckOutType.None)
				{
					itemToDeclare.File.CheckOut();
					ULS.SendTraceTag(963851827u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "DeclareItem: Item checked out because it was CheckedOut before DeclareItem was called. Item: {0}", itemToDeclare.Url);
				}
			}
			if (parentList.AllowDeletion)
			{
				SPList list = web.GetList(parentList.RootFolder.ServerRelativeUrl);
				list.AllowDeletion = false;
				list.Update();
			}
			Utility.WriteAuditEvent(itemToDeclare.Audit, PolicyResourceManager.Ids.AuditEvent_RecordDeclared, PolicyResourceManager.Ids.AuditSource_Records, user.ID, string.Empty);
		});
		ULS.SendTraceTag(4035489u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Successfully declared item {0} as a record.", itemToDeclare.Url);
		return listUpdated;
	}

	internal static void CheckIfItemCanBeDeclaredRecord(SPListItem item)
	{
		if (item.ContentTypeId.IsChildOf(SPBuiltInContentTypeId.Folder))
		{
			throw new ItemCannotBeDeclaredUndeclaredRecordException(Utility.GetResourceString(PolicyResourceManager.Ids.InPlaceRecords_ErrorMessage_CantDeclareFolder));
		}
	}

	internal static void BlockItemForDeletionAsSystem(SPListItem item, string lockName, bool blockItem, bool updateNow)
	{
		bool flag = false;
		if (updateNow && IsLocked(item) && item.File != null && item.File.CheckOutType != SPFile.SPCheckOutType.None)
		{
			using (EventReceiverUtility.GetDisabledEventFiringScope())
			{
				item.File.UndoCheckOut();
			}
			flag = true;
		}
		SetDeleteBlockBitOnItem(item, lockName, blockItem);
		if (!updateNow)
		{
			return;
		}
		using (EventReceiverUtility.GetDisabledEventFiringScope())
		{
			item.Update();
			if (flag)
			{
				item.File.CheckOut();
			}
		}
	}

	public static void DeleteAllPreviousVersionsOfListItem(SPListItem item, bool deleteMajorVersions)
	{
		if (item == null)
		{
			throw new ArgumentNullException("item");
		}
		HoldSettings holdSettings = new HoldSettings(item.Web.Site);
		DateTime createdDate = PreservationSiteEventReceiver.GetCreatedDate(item);
		DateTime modifiedDate = PreservationSiteEventReceiver.GetModifiedDate(item);
		if (holdSettings.IsOnHold(item.Web.ServerRelativeUrl, createdDate, modifiedDate))
		{
			ULS.SendTraceTag(1966743u, ULSCat.msoulscat_DLC_Discovery, ULSTraceLevel.Verbose, "Item {0} is in a site that is preserved and cannot have any versions expired.", item.Url);
			return;
		}
		SPListItemVersionCollection versions = item.Versions;
		int count = versions.Count;
		for (int num = count - 1; num >= 0; num--)
		{
			SPListItemVersion sPListItemVersion = versions[num];
			if (!sPListItemVersion.IsCurrentVersion && (deleteMajorVersions || sPListItemVersion.Level != SPFileLevel.Published))
			{
				sPListItemVersion.Delete();
			}
		}
		if (item.File == null || !item.File.Exists)
		{
			return;
		}
		SPFileVersionCollection versions2 = item.File.Versions;
		int count2 = versions2.Count;
		for (int num2 = count2 - 1; num2 >= 0; num2--)
		{
			SPFileVersion sPFileVersion = versions2[num2];
			if (!sPFileVersion.IsCurrentVersion && (deleteMajorVersions || sPFileVersion.Level != SPFileLevel.Published))
			{
				sPFileVersion.Delete();
			}
		}
	}

	public static void BulkDeclareItemsAsRecords(string itemStr, SPList parentList)
	{
		if (string.IsNullOrEmpty(itemStr))
		{
			throw new ArgumentNullException("itemStr");
		}
		if (parentList == null)
		{
			throw new ArgumentNullException("parentList");
		}
		SPWeb parentWeb = parentList.ParentWeb;
		SPUser currentUser = parentWeb.CurrentUser;
		SPWeb rootWeb = parentWeb.Site.RootWeb;
		BulkDeclareItemsAsRecords(itemStr, parentList, currentUser, rootWeb);
	}

	internal static void BulkDeclareItemsAsRecords(string itemStr, SPList parentList, SPUser currentUser, SPWeb rootWeb)
	{
		if (DoesUserHavePermissionsAndRestrictionsToDeclare(parentList, rootWeb, out var restrictions))
		{
			string parentListUrl = parentList.RootFolder.Url;
			SPWeb parentWeb = parentList.ParentWeb;
			SPSite site = parentWeb.Site;
			CommonUtilities.RunWithElevatedSiteAndWebEx(site, parentWeb, allowUnsafeUpdates: false, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				SPList parentList2 = parentList;
				if (isNewUserToken)
				{
					parentList2 = Utility.GetListFromWeb(webElev, parentListUrl);
				}
				BulkDeclareItemsAsRecordsAsSystem(itemStr, parentList2, webElev, restrictions, currentUser);
			});
			return;
		}
		throw new UnauthorizedAccessException();
	}

	internal static void BulkDeclareItemsAsRecordsAsSystem(string itemStr, SPList parentList, SPWeb elevatedWeb, RecordRestrictions restrictions, SPUser user)
	{
		string[] array = itemStr.Split('|');
		bool flag = false;
		string message = null;
		string[] array2 = array;
		foreach (string s in array2)
		{
			int num = int.Parse(s, CultureInfo.InvariantCulture);
			if (num == 0)
			{
				continue;
			}
			SPListItem sPListItem = null;
			try
			{
				sPListItem = parentList.GetItemById(num);
				if (!IsRecord(sPListItem))
				{
					DeclareItemAsRecordAsSystem(sPListItem, elevatedWeb, restrictions, user);
				}
			}
			catch (ArgumentException ex)
			{
				ULS.SendTraceTag(1700881460u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "BulkDeclareItemsAsRecordsAsSystem: Failed to get an item.  ItemId: {0}, Exception message: {1}", num, ex.Message);
				flag = true;
				message = Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionItemCannotBeDeclaredARecord);
			}
			catch (ItemCannotBeDeclaredUndeclaredRecordException ex2)
			{
				ULS.SendTraceTag(1651716197u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "BulkDeclareItemsAsRecordsAsSystem: Failed in declaring an item.  Item: {0}, Exception message: {1}", (sPListItem != null) ? sPListItem.Url : "<null>", ex2.Message);
				flag = true;
				message = ex2.Message;
			}
		}
		if (flag)
		{
			throw new ItemCannotBeDeclaredUndeclaredRecordException(message);
		}
	}

	internal static void BulkUndeclareAllItemsInList(SPList parentList)
	{
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(parentList, delegate(SPListItem item)
		{
			if (IsRecord(item))
			{
				UndeclareItemAsRecord(item);
			}
		}, delegate(SPListItem item, Exception e)
		{
			ULS.SendTraceTag(963210605u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.High, "BulkUndeclareAllItemsInList: Failed in undeclaring an item.  Item: {0}, Exception message: {1}", (item != null) ? item.Url : "<null>", e.Message);
			return false;
		});
	}

	public static void BulkUndeclareItemsAsRecords(string itemStr, SPList parentList)
	{
		if (string.IsNullOrEmpty(itemStr))
		{
			throw new ArgumentNullException("itemStr");
		}
		if (parentList == null)
		{
			throw new ArgumentNullException("parentList");
		}
		bool flag = false;
		string message = null;
		string[] array = itemStr.Split('|');
		string[] array2 = array;
		foreach (string s in array2)
		{
			int num = int.Parse(s, CultureInfo.InvariantCulture);
			if (num == 0)
			{
				continue;
			}
			SPListItem sPListItem = null;
			try
			{
				sPListItem = parentList.GetItemById(num);
				if (IsRecord(sPListItem))
				{
					UndeclareItemAsRecord(sPListItem);
				}
			}
			catch (ItemCannotBeDeclaredUndeclaredRecordException ex)
			{
				ULS.SendTraceTag(1701917539u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "BulkUndeclareItemsAsRecordsAsSystem: Failed in undeclaring an item.  Item: {0}, Exception message: {1}", (sPListItem != null) ? sPListItem.Url : "<null>", ex.Message);
				flag = true;
				message = ex.Message;
			}
		}
		if (flag)
		{
			throw new ItemCannotBeDeclaredUndeclaredRecordException(message);
		}
	}

	internal static bool GetBoolIprProperty(SPList list, string propName)
	{
		return CommonUtilities.GetBoolIprProperty(list, propName);
	}

	public static bool IsInPlaceRecordsEnabled(SPList list)
	{
		CommonUtilities.ConfirmNotNull(list, "list");
		return GetBoolIprProperty(list, "ecm_ListFieldsReadyForIPR");
	}

	internal static bool GetListAllowsManualRecordDeclaration(SPList list, SPPropertyBag siteProperties)
	{
		if (GetBoolIprProperty(list, "ecm_IPRListUseListSpecific"))
		{
			return GetBoolIprProperty(list, "ecm_AllowManualDeclaration");
		}
		return GetAllowManualDeclarationForSiteOnPropertyBag(siteProperties);
	}

	internal static bool GetListSupportsDeleteBlocking(SPList list)
	{
		return GetBoolIprProperty(list, "ecm_ListReadyForIPR");
	}

	internal static void SetBoolIprProperty(SPList list, string propName, bool value, bool updateNow)
	{
		bool needUpdate = false;
		SetBoolIprPropertyCore(list, propName, value, updateNow, ref needUpdate);
	}

	internal static void SetBoolIprPropertyCore(SPList list, string propName, bool? value, bool updateNow, ref bool needUpdate)
	{
		if (list == null)
		{
			throw new ArgumentNullException("list");
		}
		if (value != CommonUtilities.GetBoolIprPropertyCore(list, propName))
		{
			if (value.HasValue)
			{
				list.RootFolder.Properties[propName] = ((value == true) ? bool.TrueString : bool.FalseString);
			}
			else
			{
				list.RootFolder.Properties.Remove(propName);
			}
			needUpdate = true;
		}
		if (updateNow && needUpdate)
		{
			list.RootFolder.Update();
			needUpdate = false;
		}
	}

	private static void SetWebIPREnabled(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		if (!web.Properties.ContainsKey("ecm_WebHasIPREnabled"))
		{
			ULS.SendTraceTag(1651716198u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "{0} was not set on web ({1}), setting it to true", "ecm_WebHasIPREnabled", web.ServerRelativeUrl);
			web.Properties.Add("ecm_WebHasIPREnabled", "true");
			web.Properties.Update();
		}
	}

	internal static bool IsInPlaceRecordsEnabled(SPWeb web)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		return web.Properties.ContainsKey("ecm_WebHasIPREnabled");
	}

	public static void UndeclareItemAsRecord(SPListItem item)
	{
		CommonUtilities.ConfirmNotNull(item, "item");
		SPListItem itemToUndeclareNonElevated = item;
		SPList parentList = itemToUndeclareNonElevated.ParentList;
		SPWeb parentWeb = parentList.ParentWeb;
		SPWeb rootWeb = parentWeb.Site.RootWeb;
		SPUser user = parentWeb.CurrentUser;
		if (SPUtility.ValidateFormDigest() && DoesUserHavePermissionsToUndeclare(parentList, rootWeb))
		{
			string restrictions = itemToUndeclareNonElevated.Properties["ecm_RecordRestrictions"]?.ToString();
			if (string.IsNullOrEmpty(restrictions))
			{
				return;
			}
			SPListItem itemToUndeclare = null;
			SPWeb web = itemToUndeclareNonElevated.Web;
			SPSite site = web.Site;
			bool bIsCheckoutUndone = false;
			CommonUtilities.RunWithElevatedSiteAndWebEx(site, web, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite site2, SPWeb web2, bool isNewUserToken)
			{
				if (Utility.HasCheckedInVersion(itemToUndeclareNonElevated.File))
				{
					itemToUndeclare = CommonUtilities.GetListItemFromWeb(web2, itemToUndeclareNonElevated.Url);
					if (itemToUndeclare.File != null && itemToUndeclare.File.CheckOutType != SPFile.SPCheckOutType.None)
					{
						if (Utility.IsFileCheckedOutByUser(itemToUndeclare.File, 1073741823))
						{
							using (EventReceiverUtility.GetDisabledEventFiringScope())
							{
								itemToUndeclare.File.UndoCheckOut();
								bIsCheckoutUndone = true;
								itemToUndeclare = CommonUtilities.GetListItemFromWeb(web2, itemToUndeclareNonElevated.Url);
							}
						}
						else
						{
							SPUser fileCheckedOutByUser = Utility.GetFileCheckedOutByUser(itemToUndeclare.File);
							if (string.Equals(fileCheckedOutByUser.LoginName, user.LoginName, StringComparison.Ordinal))
							{
								ULS.SendTraceTag(3446943u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UneclareItem: Item is checked out to the current user.  Undeclare to process with non-elevated item.");
								itemToUndeclare = itemToUndeclareNonElevated;
							}
							else
							{
								if (!user.IsSiteAdmin || !restrictions.Contains(RecordRestrictions.BlockEdit.ToString()))
								{
									ULS.SendTraceTag(1681405808u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UneclareItem Error: Item cannot be undeclared since it is checked out to {0}", (fileCheckedOutByUser != null) ? fileCheckedOutByUser.LoginName : "Unknown user");
									throw new ItemCannotBeDeclaredUndeclaredRecordException(Utility.GetResourceString(PolicyResourceManager.Ids.ExceptionItemCannotBeUndeclaredARecord));
								}
								ULS.SendTraceTag(5007239u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UneclareItem: Item is checked out to another user, and a site administrator wishes to undeclare.  Discarding check-out so the process can continue.");
								using (EventReceiverUtility.GetDisabledEventFiringScope())
								{
									itemToUndeclare.File.UndoCheckOut();
									bIsCheckoutUndone = true;
									itemToUndeclare = CommonUtilities.GetListItemFromWeb(web2, itemToUndeclareNonElevated.Url);
								}
							}
						}
					}
				}
				else
				{
					ULS.SendTraceTag(1966744u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "UneclareItem: Item does not have a checked-in version.  Proceding with non-elevated instance.");
					itemToUndeclare = itemToUndeclareNonElevated;
				}
				bool flag = IsLocked(itemToUndeclareNonElevated);
				bool flag2 = false;
				ULS.SendTraceTag(4208099u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Undeclaring item: {0}", itemToUndeclare.Url);
				if (GetClassForCustomRecordsCode(site2) is IRecordUndeclarationHandler)
				{
					RecordOperationResult recordOperationResult = ExecuteCustomCodeForUndeclaration(site2, itemToUndeclare);
					if (recordOperationResult == RecordOperationResult.CancelRecordProcessing)
					{
						return;
					}
				}
				SetRecordStatus(itemToUndeclare, value: false);
				BlockItemForDeletionAsSystem(itemToUndeclare, "ecm_InPlaceRecordLock", blockItem: false, updateNow: false);
				itemToUndeclare.Properties["ecm_RecordRestrictions"] = string.Empty;
				itemToUndeclare[FieldId.DeclaredRecord] = null;
				Expiration.OnScheduleChange(itemToUndeclare, bUpdateItem: false);
				using (EventReceiverUtility.GetDisabledEventFiringScope())
				{
					itemToUndeclare[FieldId.DeclaredRecord] = null;
					ULS.SendTraceTag(875854386u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "UndeclareItem: Updating Declare bit on item {0}", itemToUndeclare.Url);
					itemToUndeclare.SystemUpdate();
					ULS.SendTraceTag(875854387u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "UndeclareItem: Updated Declare bit on item {0}, {1}", itemToUndeclare.Url, itemToUndeclare.Properties["ecm_RecordRestrictions"].ToString());
					if (flag)
					{
						flag2 = UnlockItemAsSystem(itemToUndeclare, web2, "ecm_InPlaceRecordLock", isCheckedOutToSystem: false);
					}
					if (bIsCheckoutUndone && flag2 && itemToUndeclare.File != null && itemToUndeclare.File.CheckOutType == SPFile.SPCheckOutType.None)
					{
						itemToUndeclare.File.CheckOut();
					}
				}
				Utility.WriteAuditEvent(itemToUndeclare.Audit, PolicyResourceManager.Ids.AuditEvent_RecordUndeclared, PolicyResourceManager.Ids.AuditSource_Records, user.ID, string.Empty);
			});
			ULS.SendTraceTag(875854388u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "UndeclareItem: Item successfully undeclared as a record: {0}", itemToUndeclare.Url);
			return;
		}
		throw new UnauthorizedAccessException();
	}

	[Obsolete("TODO(SCrock): Remove this overload.")]
	public static RecordRestrictions GetRecordDefinitionForSite(Guid siteId)
	{
		using SPSite site = new SPSite(siteId);
		return GetRecordDefinitionForSite(site);
	}

	public static RecordRestrictions GetRecordDefinitionForSite(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return GetRecordDefinitionForSiteOnPropertyBag(site.RootWeb.Properties);
	}

	internal static RecordRestrictions GetRecordDefinitionForSiteOnPropertyBag(SPPropertyBag bag)
	{
		RecordRestrictions result = RecordRestrictions.None;
		if (!string.IsNullOrEmpty(bag["ecm_SiteRecordRestrictions"]))
		{
			result = (RecordRestrictions)Enum.Parse(typeof(RecordRestrictions), bag["ecm_SiteRecordRestrictions"]);
		}
		return result;
	}

	public static RecordDeclarationPermissions GetDeclareByPermissionsForSite(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return GetDeclareByPermissionsForSiteOnPropertyBag(site.RootWeb.Properties);
	}

	internal static RecordDeclarationPermissions GetDeclareByPermissionsForSiteOnPropertyBag(SPPropertyBag bag)
	{
		string value = bag["ecm_SiteRecordDeclarationBy"];
		if (string.IsNullOrEmpty(value))
		{
			return RecordDeclarationPermissions.AllListContributors;
		}
		return (RecordDeclarationPermissions)Enum.Parse(typeof(RecordDeclarationPermissions), value);
	}

	public static RecordDeclarationPermissions GetUndeclareByPermissionsForSite(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		return GetUndeclareByPermissionsForSiteOnPropertyBag(site.RootWeb.Properties);
	}

	internal static bool IsRecordsCenter(SPWeb web)
	{
		return string.CompareOrdinal(web.WebTemplate, "OFFILE") == 0;
	}

	internal static RecordDeclarationPermissions GetUndeclareByPermissionsForSiteOnPropertyBag(SPPropertyBag bag)
	{
		string value = bag["ecm_SiteRecordUndeclarationBy"];
		if (string.IsNullOrEmpty(value))
		{
			return RecordDeclarationPermissions.OnlyAdmins;
		}
		return (RecordDeclarationPermissions)Enum.Parse(typeof(RecordDeclarationPermissions), value);
	}

	internal static bool GetAllowManualDeclarationForSiteOnPropertyBag(SPPropertyBag bag)
	{
		string value = bag["ecm_SiteRecordDeclarationDefault"];
		if (string.IsNullOrEmpty(value))
		{
			return false;
		}
		return bool.Parse(value);
	}

	internal static bool GetBoolValueFromHashtable(Hashtable table, string key)
	{
		bool result = false;
		object obj = table[key];
		string value = string.Empty;
		if (obj != null)
		{
			value = obj.ToString();
		}
		if (!string.IsNullOrEmpty(value) && !bool.TryParse(value, out result))
		{
			return false;
		}
		return result;
	}

	[Obsolete("TODO(SCrock): Remove this overload.")]
	public static void SetRecordDefinitionForSite(Guid siteId, RecordRestrictions restrictions)
	{
		using SPSite site = new SPSite(siteId);
		SetRecordDefinitionForSite(site, restrictions);
	}

	public static void SetRecordDefinitionForSite(SPSite site, RecordRestrictions restrictions)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (isActiveRestriction(restrictions, RecordRestrictions.BlockEdit) && !isActiveRestriction(restrictions, RecordRestrictions.BlockDelete))
		{
			throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.RecordSettings_Definition_NoBlockEditWithoutDelete));
		}
		site.RootWeb.Properties["ecm_SiteRecordRestrictions"] = restrictions.ToString();
		site.RootWeb.Properties.Update();
	}

	internal static bool GetCachedAllowManualRecordDeclarationSetting(ICachedList list, Hashtable siteProperties)
	{
		if (list.RecordsUseListSetting)
		{
			return list.RecordsAllowManualDeclareSetting;
		}
		return GetCachedAllowManualDeclarationSiteSetting(siteProperties);
	}

	private static bool GetCachedAllowManualDeclarationSiteSetting(Hashtable siteProperties)
	{
		string text = string.Empty;
		string text2 = "ecm_SiteRecordDeclarationDefault";
		bool flag = false;
		try
		{
			text = siteProperties[text2.ToLower(CultureInfo.InvariantCulture)] as string;
		}
		catch (KeyNotFoundException)
		{
		}
		return !string.IsNullOrEmpty(text) && text.ToString().Equals(bool.TrueString, StringComparison.OrdinalIgnoreCase);
	}

	internal static RecordDeclarationPermissions GetCachedDeclarePermissions(Hashtable siteProperties)
	{
		return GetCachedPermissions(siteProperties, "ecm_SiteRecordDeclarationBy");
	}

	internal static RecordDeclarationPermissions GetCachedUndeclarePermissions(Hashtable siteProperties)
	{
		return GetCachedPermissions(siteProperties, "ecm_SiteRecordUndeclarationBy");
	}

	private static RecordDeclarationPermissions GetCachedPermissions(Hashtable properties, string permissionKey)
	{
		string value = string.Empty;
		try
		{
			value = properties[permissionKey.ToLower(CultureInfo.InvariantCulture)] as string;
		}
		catch (KeyNotFoundException)
		{
		}
		if (string.IsNullOrEmpty(value))
		{
			return RecordDeclarationPermissions.AllListContributors;
		}
		return (RecordDeclarationPermissions)Enum.Parse(typeof(RecordDeclarationPermissions), value);
	}

	public static bool IsOnHold(SPListItem item)
	{
		return CommonUtilities.IsOnHold(item);
	}

	public static bool IsDeleteBlocked(SPListItem item)
	{
		return CommonUtilities.IsDeleteBlocked(item);
	}

	public static bool IsRecord(SPListItem item)
	{
		return CommonUtilities.IsRecord(item);
	}

	public static DateTime? RecordDeclarationDate(SPListItem item)
	{
		CommonUtilities.ConfirmNotNull(item, "item");
		if (!IsRecord(item))
		{
			return null;
		}
		return (DateTime?)item[FieldId.DeclaredRecord];
	}

	public static bool IsInPlaceRecordsEnabled(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		SPFeature sPFeature = null;
		try
		{
			sPFeature = site.Features[Microsoft.Office.DocumentManagement.Internal.DlcFeatureIds.InPlaceRecords];
		}
		catch (ArgumentException)
		{
		}
		return sPFeature != null;
	}

	public static bool IsLocked(SPListItem item)
	{
		return IsLocked(item, checkParentList: true);
	}

	internal static bool IsLocked(SPListItem item, bool checkParentList)
	{
		CommonUtilities.ConfirmNotNull(item, "item");
		int holdAndRecordStatus = CommonUtilities.GetHoldAndRecordStatus(item, checkParentList);
		return ((ulong)holdAndRecordStatus & 1uL) != 0;
	}

	internal static bool HasRecords(SPList list)
	{
		if (GetBoolIprProperty(list, "ecm_ListFieldsReadyForIPR"))
		{
			SPField sPField = CommonUtilities.TryGetField(list.Fields, FieldId.HoldRecordStatus);
			if (sPField != null)
			{
				return Microsoft.Office.DocumentManagement.CommonUtility.CheckIfListContainsEx(sPField.Indexed ? Hold.HasRecordsQueryIndexedForList : Hold.HasRecordsQuery, list, null, fRecursive: true, fDefaultOnThrottle: true);
			}
		}
		return false;
	}

	private static int getHoldAndRecordStatus(SPListItem item)
	{
		return CommonUtilities.getHoldAndRecordStatus(item);
	}

	internal static bool DoesUserHavePermissionsToLock(SPList list)
	{
		return list.DoesUserHavePermissions(SPBasePermissions.ManageLists);
	}

	internal static bool DoesUserHavePermissionsToUnlock(SPList list)
	{
		return DoesUserHavePermissionsToLock(list);
	}

	internal static bool DoesUserHavePermissionsAndRestrictionsToDeclare(SPList list, SPWeb rootWeb, out RecordRestrictions restrictions)
	{
		RecordDeclarationPermissions perms = RecordDeclarationPermissions.Invalid;
		RecordRestrictions tempRestrictions = RecordRestrictions.BlockDelete | RecordRestrictions.BlockEdit;
		if (SecurityUtilities.DoesUserHaveAccessToRootwebProperties(list.ParentWeb.Site))
		{
			perms = GetDeclareByPermissionsForSiteOnPropertyBag(rootWeb.Properties);
			restrictions = GetRecordDefinitionForSiteOnPropertyBag(rootWeb.Properties);
		}
		else
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(list.ParentWeb.Site, rootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				perms = GetDeclareByPermissionsForSiteOnPropertyBag(webElev.Properties);
				tempRestrictions = GetRecordDefinitionForSiteOnPropertyBag(webElev.Properties);
			});
			restrictions = tempRestrictions;
		}
		return DoesUserHavePermissionsBasedOnListProperty(list, perms);
	}

	internal static bool CachedDoesUserHavePermissionsToDeclare(SPList list, Hashtable rootWebProperties)
	{
		RecordDeclarationPermissions cachedDeclarePermissions = GetCachedDeclarePermissions(rootWebProperties);
		return DoesUserHavePermissionsBasedOnListProperty(list, cachedDeclarePermissions);
	}

	internal static bool DoesUserHavePermissionsToUndeclare(SPList list, SPWeb rootWeb)
	{
		RecordDeclarationPermissions perms = RecordDeclarationPermissions.Invalid;
		if (SecurityUtilities.DoesUserHaveAccessToRootwebProperties(list.ParentWeb.Site))
		{
			perms = GetUndeclareByPermissionsForSiteOnPropertyBag(rootWeb.Properties);
		}
		else
		{
			CommonUtilities.RunWithElevatedSiteAndWebEx(list.ParentWeb.Site, rootWeb, allowUnsafeUpdates: true, isImpersonationStateCheckBypassed: false, delegate(SPSite siteElev, SPWeb webElev, bool isNewUserToken)
			{
				perms = GetUndeclareByPermissionsForSiteOnPropertyBag(webElev.Properties);
			});
		}
		return DoesUserHavePermissionsBasedOnListProperty(list, perms);
	}

	internal static bool CachedDoesUserHavePermissionsToUndeclare(SPList list, Hashtable rootWebProperties)
	{
		RecordDeclarationPermissions cachedUndeclarePermissions = GetCachedUndeclarePermissions(rootWebProperties);
		return DoesUserHavePermissionsBasedOnListProperty(list, cachedUndeclarePermissions);
	}

	private static bool DoesUserHavePermissionsBasedOnListProperty(SPList list, RecordDeclarationPermissions perms)
	{
		if (list == null)
		{
			return false;
		}
		return perms switch
		{
			RecordDeclarationPermissions.AllListContributors => list.DoesUserHavePermissions(SPBasePermissions.EditListItems), 
			RecordDeclarationPermissions.OnlyAdmins => list.DoesUserHavePermissions(SPBasePermissions.ManageLists), 
			_ => false, 
		};
	}

	internal static bool EnsureListField(SPFieldCollection listFields, SPField fieldToEnsure)
	{
		bool flag = false;
		flag = !listFields.ContainsField(fieldToEnsure.InternalName);
		if (flag)
		{
			listFields.Add(fieldToEnsure);
		}
		return flag;
	}

	internal static bool isActiveRestriction(RecordRestrictions currentRestrictions, RecordRestrictions checkForThisRestriction)
	{
		return (currentRestrictions & checkForThisRestriction) == checkForThisRestriction;
	}

	public static void BypassLocks(SPListItem item, BypassLockedItemDelegateMethod callWithLockingBypassed)
	{
		CommonUtilities.BypassLocks(item, callWithLockingBypassed);
	}
}
