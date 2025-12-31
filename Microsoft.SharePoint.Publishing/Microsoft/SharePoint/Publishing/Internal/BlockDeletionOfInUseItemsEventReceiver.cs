using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class BlockDeletionOfInUseItemsEventReceiver : SPItemEventReceiver
{
	internal static void RegisterIfNeeded(SPList list)
	{
		ULS.SendTraceTag(913323365u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "{0}", "Start BlockDeletionOfInUseItemsEventReceiver.RegisterEventsIfNeeded()");
		SPEventReceiverDefinitionCollection eventReceivers = list.EventReceivers;
		Type typeFromHandle = typeof(BlockDeletionOfInUseItemsEventReceiver);
		string text = typeFromHandle.Assembly.FullName.ToString();
		string fullName = typeFromHandle.FullName;
		foreach (SPEventReceiverDefinition item in eventReceivers)
		{
			if (item.Assembly == text && item.Class == fullName && item.Type == SPEventReceiverType.ItemDeleting)
			{
				return;
			}
		}
		SPEventReceiverDefinition sPEventReceiverDefinition2 = eventReceivers.Add();
		sPEventReceiverDefinition2.Name = "BlockDeletionOfInUseItemsEventReceiver (added via OM)";
		sPEventReceiverDefinition2.Type = SPEventReceiverType.ItemDeleting;
		sPEventReceiverDefinition2.SequenceNumber = 1000;
		sPEventReceiverDefinition2.Assembly = text;
		sPEventReceiverDefinition2.Class = fullName;
		sPEventReceiverDefinition2.Data = "";
		sPEventReceiverDefinition2.Filter = "";
		sPEventReceiverDefinition2.Update();
		ULS.SendTraceTag(913323366u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "{0}", "End BlockDeletionOfInUseItemsEventReceiver.RegisterEventsIfNeeded()");
	}

	internal static void Unregister(SPList list)
	{
		ULS.SendTraceTag(942831990u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Start BlockDeletionOfInUseItemsEventReceiver.Unregister()");
		SPEventReceiverDefinitionCollection eventReceivers = list.EventReceivers;
		bool flag = false;
		Type typeFromHandle = typeof(BlockDeletionOfInUseItemsEventReceiver);
		string text = typeFromHandle.Assembly.FullName.ToString();
		string fullName = typeFromHandle.FullName;
		checked
		{
			for (int num = eventReceivers.Count - 1; num >= 0; num--)
			{
				SPEventReceiverDefinition sPEventReceiverDefinition = eventReceivers[num];
				if (sPEventReceiverDefinition.Assembly == text && sPEventReceiverDefinition.Class == fullName && sPEventReceiverDefinition.Type == SPEventReceiverType.ItemDeleting)
				{
					ULS.SendTraceTag(942831991u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "End: BlockDeletionOfInUseItemsEventReceiver.Unregister : Found event receiver, deleting.  assemblyName='{0}', className='{1}'.", text, fullName);
					sPEventReceiverDefinition.Delete();
					flag = true;
					break;
				}
			}
			if (flag)
			{
				ULS.SendTraceTag(942831992u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "End: BlockDeletionOfInUseItemsEventReceiver.Unregister : {0}", fullName);
			}
			else
			{
				ULS.SendTraceTag(942831993u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "End: BlockDeletionOfInUseItemsEventReceiver.Unregister : {0} skipped because event receiver was not registered", fullName);
			}
		}
	}

	public override void ItemDeleting(SPItemEventProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		ULS.SendTraceTag(913323367u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "BlockDeletionOfInUseItemsEventReceiver:ItemDeleting: before deleting {0}", properties.WebUrl);
		CommonUtilities.ConfirmNotNull(properties, "properties");
		SPListItem listItem = properties.ListItem;
		using (SPWeb sPWeb = properties.OpenWeb())
		{
			if (listItem != null && listItem.FileSystemObjectType == SPFileSystemObjectType.Folder)
			{
				SPFolder folder = sPWeb.GetFolder(properties.BeforeUrl);
				string nameOfFileInUse = string.Empty;
				if (IsFolderContainsFileInUse(folder, ref nameOfFileInUse) && !sPWeb.Site.IsSmallBusinessWebsite())
				{
					properties.Status = SPEventReceiverStatus.CancelWithError;
					properties.ErrorMessage = Resources.GetFormattedString("ErrorCanNotDeleteFolderContainsReferencedPageLayout", nameOfFileInUse);
				}
			}
			else if (listItem != null && listItem.FileSystemObjectType == SPFileSystemObjectType.File)
			{
				SPFile file = sPWeb.GetFile(listItem.Url);
				if (file != null)
				{
					SPLinkCollection backwardLinks = file.BackwardLinks;
					if (backwardLinks.Count > 0)
					{
						bool flag = sPWeb.Site.IsSmallBusinessWebsite();
						string currentlyAppliedPackageUrl = string.Empty;
						if (flag)
						{
							DesignPackageInfo currentlyAppliedPackage = DesignPackageUtilities.GetCurrentlyAppliedPackage(sPWeb.Site);
							currentlyAppliedPackageUrl = sPWeb.Site.GetSmallBusinessCurrentlyAppliedPackageUrl(currentlyAppliedPackage);
						}
						foreach (SPLink item in backwardLinks)
						{
							if (!item.ServerRelativeUrl.StartsWith(file.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase) && (!flag || DesignPackageUtilities.IsAssetPartOfCurrentPackageOrSharepointPackage(file.ServerRelativeUrl, currentlyAppliedPackageUrl)))
							{
								properties.Status = SPEventReceiverStatus.CancelWithError;
								properties.ErrorMessage = Resources.GetString("ErrorCanNotDeleteReferencedPageLayout");
								break;
							}
						}
					}
				}
			}
		}
		ULS.SendTraceTag(913323368u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "BlockDeletionOfInUseItemsEventReceiver:ItemDeleting: function ends {0}", properties.WebUrl);
	}

	private static bool IsFolderContainsFileInUse(SPFolder folder, ref string nameOfFileInUse)
	{
		bool doesContain = false;
		string fileName = string.Empty;
		ContentIterator ci = new ContentIterator();
		ci.ProcessFilesInFolder(folder, fRecursive: true, delegate(SPFile file)
		{
			if (file != null && file.BackwardLinks.Count > 0)
			{
				doesContain = true;
				fileName = file.Name;
				ci.Cancel = true;
			}
		}, null);
		nameOfFileInUse = fileName;
		return doesContain;
	}
}
