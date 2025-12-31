using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.Publishing.Internal;

internal static class WorkflowUtilities
{
	internal const string EditCancelsO12WorkflowNodeName = "ItemChangeStop";

	internal const string EditCancelsNoCodeWorkflowNodeName = "CancelonChange";

	internal static string GetTaskNavigationUrl(ICachedWorkflowTask task)
	{
		ICachedList parentList = task.ParentList;
		return SiteAdminUrls.GetUrl(SiteAdminPages.WorkflowTask) + "?List=" + SPHttpUtility.UrlKeyValueEncode(parentList.UniqueId.ToString()) + "&ID=" + SPHttpUtility.UrlKeyValueEncode(task.ListItemId.ToString(CultureInfo.InvariantCulture)) + "&Source=" + SPHttpUtility.UrlKeyValueEncode(ConsoleUtilities.RemoveAuthoringErrors(ConsoleUtilities.CleanDisplayModeUrl(CommonUtilities.CurrentUri.PathAndQuery)));
	}

	internal static void AddElementsRecursively(ref Hashtable ht, XmlNode node)
	{
		foreach (XmlNode childNode in node.ChildNodes)
		{
			string key = XmlConvert.DecodeName(childNode.LocalName);
			if (childNode.HasChildNodes)
			{
				if (childNode.ChildNodes.Count == 1 && !childNode.FirstChild.HasChildNodes)
				{
					ht[key] = childNode.InnerText;
				}
				else
				{
					AddElementsRecursively(ref ht, childNode);
				}
			}
			else
			{
				ht[key] = childNode.InnerText;
			}
		}
	}

	internal static Hashtable FlattenXmlToHashtable(string strXml)
	{
		Hashtable ht = new Hashtable();
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(strXml)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlNode firstChild = xmlDocument.FirstChild;
		AddElementsRecursively(ref ht, firstChild);
		return ht;
	}

	internal static bool DoesWorkflowCancelWhenItemEdited(string associationXml)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(associationXml))
		{
			Hashtable hashtable = FlattenXmlToHashtable(associationXml);
			string value = string.Empty;
			if (hashtable.Contains("CancelonChange"))
			{
				value = (string)hashtable["CancelonChange"];
			}
			else if (hashtable.Contains("ItemChangeStop"))
			{
				value = (string)hashtable["ItemChangeStop"];
			}
			if (!string.IsNullOrEmpty(value))
			{
				result = bool.Parse(value);
			}
		}
		return result;
	}

	internal static bool DoesWorkflowCancelWhenItemEdited(CachedWorkflow wf)
	{
		return DoesWorkflowCancelWhenItemEdited(wf.ParentAssociationData);
	}

	internal static bool DoesWorkflowCancelWhenItemEdited(SPWorkflowAssociation wf)
	{
		return DoesWorkflowCancelWhenItemEdited(wf.AssociationData);
	}

	internal static ICachedWorkflowTask GetCurrentUserApprovalTask(ICachedListItem listItem)
	{
		ICachedWorkflowTask result = null;
		SPUser contextualUser = ConsoleUtilities.ContextualUser;
		if (contextualUser != null && listItem.DefaultApprovalWorkflowId != Guid.Empty)
		{
			int iD = contextualUser.ID;
			foreach (CachedWorkflow workflow in listItem.Workflows)
			{
				if (!(workflow.AssociationId == listItem.DefaultApprovalWorkflowId) || (workflow.InternalState & SPWorkflowState.Running) != SPWorkflowState.Running)
				{
					continue;
				}
				foreach (ICachedWorkflowTask task in workflow.Tasks)
				{
					if (!task.IsCompleted && GetIsTaskAssignedToUserOrGroup(task, iD))
					{
						result = task;
						break;
					}
				}
			}
		}
		return result;
	}

	internal static List<ICachedWorkflowTask> GetCurrentUserWorkflowTasks(ICachedListItem listItem)
	{
		List<ICachedWorkflowTask> list = new List<ICachedWorkflowTask>();
		SPUser contextualUser = ConsoleUtilities.ContextualUser;
		if (contextualUser != null)
		{
			int iD = contextualUser.ID;
			try
			{
				foreach (CachedWorkflow workflow in listItem.Workflows)
				{
					foreach (ICachedWorkflowTask task in workflow.Tasks)
					{
						if (!task.IsCompleted && GetIsTaskAssignedToUserOrGroup(task, iD))
						{
							list.Add(task);
						}
					}
				}
			}
			catch (NullReferenceException)
			{
			}
		}
		return list;
	}

	internal static SPWorkflow GetRunningDefaultApprovalWorkflow(SPListItem item)
	{
		Guid defaultContentApprovalWorkflowId = item.ParentList.DefaultContentApprovalWorkflowId;
		SPWorkflow result = null;
		if (defaultContentApprovalWorkflowId != Guid.Empty)
		{
			foreach (SPWorkflow workflow in item.Workflows)
			{
				if ((workflow.InternalState & SPWorkflowState.Running) == SPWorkflowState.Running && workflow.AssociationId == defaultContentApprovalWorkflowId)
				{
					result = workflow;
					break;
				}
			}
		}
		return result;
	}

	internal static CachedWorkflow GetRunningDefaultApprovalWorkflow(ICachedListItem item)
	{
		CachedWorkflow result = null;
		if (item.DefaultApprovalWorkflowId != Guid.Empty)
		{
			foreach (CachedWorkflow workflow in item.Workflows)
			{
				if ((workflow.InternalState & SPWorkflowState.Running) == SPWorkflowState.Running && workflow.AssociationId == item.DefaultApprovalWorkflowId)
				{
					result = workflow;
					break;
				}
			}
		}
		return result;
	}

	internal static bool IsDefaultApprovalWorkflowConfigured(ICachedListItem listItem)
	{
		return listItem.DefaultApprovalWorkflowId != Guid.Empty;
	}

	internal static bool IsDefaultApprovalWorkflowRunning(ICachedListItem item)
	{
		return null != GetRunningDefaultApprovalWorkflow(item);
	}

	internal static bool IsApprovalWorkflowTaskActiveForUser(ICachedListItem listItem)
	{
		return GetCurrentUserApprovalTask(listItem) != null;
	}

	internal static void SetApprovalWorkflowAssociationData(SPWorkflowAssociation approvalWorkflow, SPWeb rootWeb)
	{
		XmlDocument xmlDocument = new XmlDocument();
		using (XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(approvalWorkflow.AssociationData)))
		{
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			xmlDocument.Load(xmlTextReader);
		}
		XmlNode documentElement = xmlDocument.DocumentElement;
		XmlNode xmlNode = CommonUtilities.FindChildXmlNodeByName(documentElement, "dataFields");
		if (xmlNode == null)
		{
			ULS.SendTraceTag(1668899895u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "SetApprovalWorkflowAssociationData: could not find node {0} in parent node {1}", "dataFields", documentElement.Name);
			return;
		}
		XmlNode xmlNode2 = CommonUtilities.FindChildXmlNodeByName(xmlNode, "SharePointListItem_RW");
		if (xmlNode2 == null)
		{
			ULS.SendTraceTag(1668899896u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "SetApprovalWorkflowAssociationData: could not find node {0} in parent node {1}", "SharePointListItem_RW", xmlNode.Name);
			return;
		}
		XmlNode xmlNode3 = CommonUtilities.FindChildXmlNodeByName(xmlNode2, "Approvers");
		if (xmlNode3 == null)
		{
			ULS.SendTraceTag(1668899897u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "SetApprovalWorkflowAssociationData: could not find node {0} in parent node {1}", "Approvers", xmlNode2.Name);
			return;
		}
		XmlNode xmlNode4 = CommonUtilities.FindChildXmlNodeByName(xmlNode3, "Assignment");
		if (xmlNode4 == null)
		{
			ULS.SendTraceTag(1668900144u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "SetApprovalWorkflowAssociationData: could not find node {0} in parent node {1}", "Assignment", xmlNode3.Name);
			return;
		}
		XmlNode xmlNode5 = CommonUtilities.FindChildXmlNodeByName(xmlNode4, "Assignee");
		if (xmlNode5 == null)
		{
			ULS.SendTraceTag(1668900145u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "SetApprovalWorkflowAssociationData: could not find node {0} in parent node {1}", "Assignee", xmlNode4.Name);
			return;
		}
		string approverGroupName = string.Empty;
		CmsSecurityUtilities.RunWithWebCulture(rootWeb, delegate
		{
			approverGroupName = Resources.GetString("GroupNameApprovers");
		});
		XmlNode xmlNode6 = xmlDocument.CreateNode(XmlNodeType.Element, "pc", "Person", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
		XmlNode xmlNode7 = xmlDocument.CreateNode(XmlNodeType.Element, "pc", "DisplayName", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
		xmlNode7.InnerText = approverGroupName;
		XmlNode xmlNode8 = xmlDocument.CreateNode(XmlNodeType.Element, "pc", "AccountId", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
		xmlNode8.InnerText = approverGroupName;
		XmlNode xmlNode9 = xmlDocument.CreateNode(XmlNodeType.Element, "pc", "AccountType", "http://schemas.microsoft.com/office/infopath/2007/PartnerControls");
		xmlNode9.InnerText = "SpUser";
		xmlNode6.AppendChild(xmlNode7);
		xmlNode6.AppendChild(xmlNode8);
		xmlNode6.AppendChild(xmlNode9);
		xmlNode5.AppendChild(xmlNode6);
		SetAssociationDataXmlNode(xmlNode4, "AssignmentType", "Parallel");
		SetAssociationDataXmlNode(xmlNode2, "EnableContentApproval", "true");
		SetAssociationDataXmlNode(xmlNode2, "CancelonChange", "true");
		SetAssociationDataXmlNode(xmlNode2, "CancelonRejection", "true");
		SetAssociationDataXmlNode(xmlNode2, "ExpandGroups", "false");
		approvalWorkflow.AssociationData = documentElement.OuterXml;
	}

	internal static void SetAssociationDataXmlNode(XmlNode parentNode, string xmlNodeName, string xmlNodeInnerText)
	{
		XmlNode xmlNode = CommonUtilities.FindChildXmlNodeByName(parentNode, xmlNodeName);
		if (xmlNode != null)
		{
			xmlNode.InnerText = xmlNodeInnerText;
			XmlAttribute xmlAttribute = xmlNode.Attributes["xsi:nil"];
			if (xmlAttribute != null)
			{
				xmlNode.Attributes.Remove(xmlAttribute);
			}
		}
		else
		{
			ULS.SendTraceTag(1668900146u, ULSCat.msoulscat_CMS_Provisioning, ULSTraceLevel.Unexpected, "SetAssociationDataXmlNode: could not find requested node {0} in parent node {1}", xmlNodeName, parentNode.Name);
		}
	}

	private static bool GetIsTaskAssignedToUserOrGroup(ICachedWorkflowTask task, int userId)
	{
		bool flag = false;
		SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(task[SPBuiltInFieldId.AssignedTo].ToString());
		int lookupId = sPFieldLookupValue.LookupId;
		if (lookupId == userId)
		{
			return true;
		}
		return ConsoleUtilities.ContextualWeb.IsCurrentUserMemberOfGroup(lookupId);
	}

	internal static void CancelApprovalWorkflowsOnCurrentItem()
	{
		SPListItem contextualListItem = ConsoleUtilities.ContextualListItem;
		if (contextualListItem == null)
		{
			return;
		}
		foreach (SPWorkflow workflow in contextualListItem.Workflows)
		{
			if ((workflow.InternalState & SPWorkflowState.Running) != SPWorkflowState.Running || !DoesWorkflowCancelWhenItemEdited(workflow.ParentAssociation))
			{
				continue;
			}
			using (new SPSecurity.SuppressAccessDeniedRedirectInScope())
			{
				try
				{
					ConsoleUtilities.CancelWorkflowAppropriately(workflow, ConsoleUtilities.ContextualSite);
				}
				catch (UnauthorizedAccessException)
				{
				}
			}
		}
	}
}
