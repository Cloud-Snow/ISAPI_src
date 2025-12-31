using System;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Holds;
using Microsoft.Office.RecordsManagement.RecordsRepository;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class HoldEventReceiver : SPItemEventReceiver
{
	internal const string ReceiverName = "ECM_RecordEventReceiver";

	internal const string ReceiverClassName = "Microsoft.Office.RecordsManagement.Internal.HoldEventReceiver";

	public override void ItemDeleting(SPItemEventProperties properties)
	{
		BlockDeleteOrMoveOperation(properties);
	}

	public override void ItemFileMoving(SPItemEventProperties properties)
	{
		BlockDeleteOrMoveOperation(properties);
	}

	public static bool IsInContentDeploymentContext()
	{
		return Utility.IsInContentDeploymentContext();
	}

	private static void BlockDeleteOrMoveOperation(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (IsInContentDeploymentContext() || BlockUpdateIfLocked(properties) || BlockDeleteIfAppropriate(properties))
		{
			return;
		}
		SPListItem listItem = properties.ListItem;
		if (listItem != null && Hold.IsItemOnHold(listItem))
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.DeleteItemOnHoldError);
			return;
		}
		SPFolder folder = listItem.Folder;
		if (folder != null && !Hold.IsDeletable(listItem.ParentList, folder))
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.DeleteFolderOnHoldError);
		}
	}

	public override void ItemUpdating(SPItemEventProperties properties)
	{
		if (!BlockUpdateIfLocked(properties))
		{
			BlockUpdateIfUndeclaring(properties);
		}
	}

	public override void ItemCheckingIn(SPItemEventProperties properties)
	{
		BlockUpdateIfLocked(properties);
	}

	public override void ItemUncheckingOut(SPItemEventProperties properties)
	{
		BlockUpdateIfLocked(properties);
	}

	public override void ItemAdded(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		string value = properties.AfterProperties[Utility.RouterMarkedRecord] as string;
		if (string.IsNullOrEmpty(value))
		{
			HandleAutoDeclaration(properties);
		}
	}

	public override void ItemUpdated(SPItemEventProperties properties)
	{
		HandleAutoDeclaration(properties);
	}

	public override void ItemCheckedIn(SPItemEventProperties properties)
	{
		HandleAutoDeclaration(properties);
	}

	private static void HandleAutoDeclaration(SPItemEventProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		if (IsInContentDeploymentContext() || properties.ListItemId <= 0 || !(properties.ListId != Guid.Empty) || !Records.ListUsesAutoDeclaration(properties.List))
		{
			return;
		}
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("HoldEventReceiver.HandleAutoDeclaration", 1000u, 20, 10);
		EventReceiverUtility.RunAndHandleVersionConflictsEx(monitoredScopeWrapper, disableEventFiring: true, properties, delegate(SPListItem item)
		{
			if (item.FileSystemObjectType == SPFileSystemObjectType.Folder || Records.IsRecord(item))
			{
				return;
			}
			if (item.FileSystemObjectType == SPFileSystemObjectType.File)
			{
				SPFile file = item.File;
				if (file != null && file.CheckOutType != SPFile.SPCheckOutType.None && !Utility.IsFileCheckedOutByUser(file, 1073741823))
				{
					return;
				}
				if (file != null && file.LockType == SPFile.SPLockType.Exclusive)
				{
					try
					{
						file.ReleaseLock(file.LockId);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1718052915u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "HandleAutoDeclaration: Exclusive lock release error {0}, {1}", ex.Message, ex.StackTrace);
						return;
					}
				}
			}
			try
			{
				Records.DeclareItemAsRecord(item, isAutoDeclare: true);
			}
			catch (ItemCannotBeDeclaredUndeclaredRecordException ex2)
			{
				ULS.SendTraceTag(1651716196u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "HandleAutoDeclaration: Failed in declaring an item.  Item: {0}, Exception message: {1}", (item != null) ? item.Url : "<null>", ex2.Message);
			}
		});
	}

	private static bool BlockUpdateIfUndeclaring(SPItemEventProperties properties)
	{
		if (IsInContentDeploymentContext() || !properties.Web.ParserEnabled || properties.ListItem == null)
		{
			return false;
		}
		SPListItem listItem = properties.ListItem;
		object beforeProp = listItem[RecordFieldNames.ItemHoldRecordStatus];
		if (BlockUpdateToProperty(properties, RecordFieldNames.ItemHoldRecordStatus, beforeProp))
		{
			return true;
		}
		beforeProp = listItem.Properties[Hold.HoldsPropertyInternalName];
		return BlockUpdateToProperty(properties, Hold.HoldsPropertyInternalName, beforeProp);
	}

	private static bool BlockUpdateToProperty(SPItemEventProperties properties, string key, object beforeProp)
	{
		string text = ((beforeProp == null) ? string.Empty : beforeProp.ToString());
		if (string.IsNullOrEmpty(text) || (key == RecordFieldNames.ItemHoldRecordStatus && text == "0"))
		{
			return false;
		}
		SPItemEventDataCollection afterProperties = properties.AfterProperties;
		string text2 = ((afterProperties[key] == null) ? string.Empty : afterProperties[key].ToString());
		if (string.IsNullOrEmpty(text2))
		{
			afterProperties[key] = text;
		}
		else if (text != text2)
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.InPlaceRecords_ErrorMessage_LockProhibitsUpdate);
			return true;
		}
		return false;
	}

	private static bool BlockUpdateIfLocked(SPItemEventProperties properties)
	{
		if (IsInContentDeploymentContext())
		{
			return false;
		}
		if (properties.ListItem != null && Records.IsLocked(properties.ListItem, checkParentList: false))
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.InPlaceRecords_ErrorMessage_LockProhibitsUpdate);
			return true;
		}
		return false;
	}

	private static bool BlockDeleteIfAppropriate(SPItemEventProperties properties)
	{
		if (IsInContentDeploymentContext())
		{
			return false;
		}
		if (properties.ListItem != null && Records.IsDeleteBlocked(properties.ListItem))
		{
			properties.Status = SPEventReceiverStatus.CancelWithError;
			properties.ErrorMessage = Utility.GetResourceString(PolicyResourceManager.Ids.InPlaceRecords_ErrorMessage_ItemNotDeletable);
			return true;
		}
		return false;
	}
}
