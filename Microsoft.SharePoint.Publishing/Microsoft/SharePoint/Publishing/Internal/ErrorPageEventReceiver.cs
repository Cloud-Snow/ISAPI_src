using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal;

internal class ErrorPageEventReceiver : SPItemEventReceiver
{
	protected SPEventReceiverType receiverType;

	public ErrorPageEventReceiver()
	{
	}

	internal ErrorPageEventReceiver(SPEventReceiverType type)
	{
		receiverType = type;
	}

	public override void ItemDeleting(SPItemEventProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		ULS.SendTraceTag(1435345u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ErrorPageDeleteEventReceiver:ItemDeleting: before deleting {0}", properties.WebUrl);
		SPSite site = properties.Site;
		CommonUtilities.ConfirmNotNull(site, "site");
		if (!string.IsNullOrWhiteSpace(site.FileNotFoundUrl))
		{
			SPListItem listItem = properties.ListItem;
			CommonUtilities.ConfirmNotNull(listItem, "listItem");
			if (!string.IsNullOrWhiteSpace(site.FileNotFoundUrl) && site.FileNotFoundUrl.Equals(new UriBuilder(new Uri(SPUtility.ConcatUrls(listItem.Web.Url, listItem.Url))).Path, StringComparison.OrdinalIgnoreCase))
			{
				properties.Status = SPEventReceiverStatus.CancelWithError;
				properties.ErrorMessage = Resources.GetFormattedString("ErrorPageCanNotDelete", listItem.DisplayName);
			}
		}
	}

	public override void ItemFileMoving(SPItemEventProperties properties)
	{
		CommonUtilities.ConfirmNotNull(properties, "properties");
		ULS.SendTraceTag(1435346u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "ErrorPageMoveEventReceiver:ItemDeleting: before deleting {0}", properties.WebUrl);
		SPSite site = properties.Site;
		CommonUtilities.ConfirmNotNull(site, "site");
		if (!string.IsNullOrWhiteSpace(site.FileNotFoundUrl))
		{
			SPListItem listItem = properties.ListItem;
			CommonUtilities.ConfirmNotNull(listItem, "listItem");
			if (site.FileNotFoundUrl.Equals(CommonUtilities.ConcatUrls(listItem.Web.Url, listItem.Url), StringComparison.OrdinalIgnoreCase))
			{
				properties.Status = SPEventReceiverStatus.CancelWithError;
				properties.ErrorMessage = Resources.GetFormattedString("ErrorPageCanNotMoveFile", listItem.DisplayName);
			}
		}
	}

	internal void RegisterIfNeeded(SPListItem itemOld, SPListItem itemNew)
	{
		Type type = GetType();
		ULS.SendTraceTag(1435347u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Start {0}.RegisterIfNeeded()", type.Name);
		if (itemNew == null)
		{
			Unregister(itemOld);
			return;
		}
		if (itemOld != null && !itemOld.ParentList.Equals(itemNew.ParentList))
		{
			Unregister(itemOld);
		}
		SPEventReceiverDefinitionCollection eventReceivers = itemNew.ParentList.EventReceivers;
		string text = type.Assembly.FullName.ToString();
		string fullName = type.FullName;
		foreach (SPEventReceiverDefinition item in eventReceivers)
		{
			if (item.Assembly == text && item.Class == fullName && item.Type == receiverType)
			{
				return;
			}
		}
		SPEventReceiverDefinition sPEventReceiverDefinition2 = eventReceivers.Add();
		sPEventReceiverDefinition2.Name = type.Name + " (added via OM)";
		sPEventReceiverDefinition2.Type = receiverType;
		sPEventReceiverDefinition2.SequenceNumber = 1000;
		sPEventReceiverDefinition2.Assembly = text;
		sPEventReceiverDefinition2.Class = fullName;
		sPEventReceiverDefinition2.Data = "";
		sPEventReceiverDefinition2.Filter = "";
		sPEventReceiverDefinition2.Update();
		ULS.SendTraceTag(1435348u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "End {0}.RegisterIfNeeded()", type.Name);
	}

	internal void Unregister(SPListItem item)
	{
		CommonUtilities.ConfirmNotNull(item, "item");
		Type type = GetType();
		ULS.SendTraceTag(1435349u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "Start {0}.Unregister()", type.Name);
		SPEventReceiverDefinitionCollection eventReceivers = item.ParentList.EventReceivers;
		bool flag = false;
		string text = type.Assembly.FullName.ToString();
		string fullName = type.FullName;
		checked
		{
			for (int num = eventReceivers.Count - 1; num >= 0; num--)
			{
				SPEventReceiverDefinition sPEventReceiverDefinition = eventReceivers[num];
				if (sPEventReceiverDefinition.Assembly == text && sPEventReceiverDefinition.Class == fullName && sPEventReceiverDefinition.Type == receiverType)
				{
					ULS.SendTraceTag(1435350u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "End: {0}.Unregister : Found event receiver, deleting.  assemblyName='{1}', className='{2}'.", type.Name, text, fullName);
					sPEventReceiverDefinition.Delete();
					flag = true;
					break;
				}
			}
			if (flag)
			{
				ULS.SendTraceTag(1435351u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "End: {0}.Unregister : {1}", type.Name, fullName);
			}
			else
			{
				ULS.SendTraceTag(1435352u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "End: {0}.Unregister : {0} skipped because event receiver was not registered", type.Name, fullName);
			}
		}
	}
}
