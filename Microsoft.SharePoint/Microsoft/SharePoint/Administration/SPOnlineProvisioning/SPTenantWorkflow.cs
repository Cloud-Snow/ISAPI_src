using System;
using System.Globalization;
using System.IO;
using System.Xml.Serialization;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Administration.SPOnlineProvisioning;

public class SPTenantWorkflow
{
	public static readonly Guid WorkItemTypeId = new Guid("06e31d1b-1bad-4811-aff4-297d51a229ba");

	public static string SerializeDeploySiteWorkflowState(SPSiteCollectionDTOInfo siteInfo)
	{
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(SPSiteCollectionDTOInfo));
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		xmlSerializer.Serialize(stringWriter, siteInfo);
		return stringWriter.ToString();
	}

	public static SPSiteCollectionDTOInfo DeserializDeploySiteWorkflowState(string workflowXml)
	{
		if (!string.IsNullOrEmpty(workflowXml))
		{
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(SPSiteCollectionDTOInfo));
			using StringReader textReader = new StringReader(workflowXml);
			return xmlSerializer.Deserialize(textReader) as SPSiteCollectionDTOInfo;
		}
		return new SPSiteCollectionDTOInfo();
	}

	public static string SerializeRemoveSiteWorkflowState(RemoveSiteWorkflowData siteInfo)
	{
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(RemoveSiteWorkflowData));
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		xmlSerializer.Serialize(stringWriter, siteInfo);
		return stringWriter.ToString();
	}

	public static RemoveSiteWorkflowData DeserializeRemoveSiteWorkflowState(string workflowXml)
	{
		if (!string.IsNullOrEmpty(workflowXml))
		{
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(RemoveSiteWorkflowData));
			using StringReader textReader = new StringReader(workflowXml);
			return xmlSerializer.Deserialize(textReader) as RemoveSiteWorkflowData;
		}
		return new RemoveSiteWorkflowData();
	}

	public static string GetAsyncSiteCollectionWorkItemSiteUrl(Guid subTypeId, string workItemData)
	{
		string empty = string.Empty;
		if (subTypeId == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.UpdateSite) || subTypeId == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.CreateSite))
		{
			WorkflowState workflowState = WorkflowState.Deserialize(workItemData);
			SPSiteCollectionDTOInfo sPSiteCollectionDTOInfo = DeserializDeploySiteWorkflowState(workflowState.WorkItemData);
			return sPSiteCollectionDTOInfo.Url;
		}
		if (subTypeId == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.RemoveSite))
		{
			WorkflowState workflowState2 = WorkflowState.Deserialize(workItemData);
			RemoveSiteWorkflowData removeSiteWorkflowData = DeserializeRemoveSiteWorkflowState(workflowState2.WorkItemData);
			return removeSiteWorkflowData.SiteUrl;
		}
		if (subTypeId == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.AddPwa) || subTypeId == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.RemovePwa))
		{
			WorkflowState workflowState3 = WorkflowState.Deserialize(workItemData);
			return workflowState3.WorkItemData;
		}
		string text = string.Format(CultureInfo.InvariantCulture, "SPTenantWorkflow: Unexpected subTypeId [{0}] for the workitem with data [{1}] during definition of a Site Collection Url for the Site Collection-related work item.", new object[2] { subTypeId, workItemData });
		ULS.SendTraceTag(6154189u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, text);
		throw new InvalidOperationException(text);
	}

	public static bool IsSameSiteAsyncWorkflows(Guid requestSubTypeId, string requestWorkItemData, Guid existingSubTypeId, string existingWorkItemData, out string siteUrl)
	{
		bool flag = false;
		siteUrl = string.Empty;
		string asyncSiteCollectionWorkItemSiteUrl = GetAsyncSiteCollectionWorkItemSiteUrl(requestSubTypeId, requestWorkItemData);
		string asyncSiteCollectionWorkItemSiteUrl2 = GetAsyncSiteCollectionWorkItemSiteUrl(existingSubTypeId, existingWorkItemData);
		flag = asyncSiteCollectionWorkItemSiteUrl.Equals(asyncSiteCollectionWorkItemSiteUrl2, StringComparison.OrdinalIgnoreCase);
		if (flag)
		{
			siteUrl = asyncSiteCollectionWorkItemSiteUrl;
		}
		return flag;
	}

	public static bool IsSiteCollectionWorkItem(Guid workflowType)
	{
		if (!(workflowType == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.UpdateSite)) && !(workflowType == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.CreateSite)) && !(workflowType == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.RemoveSite)) && !(workflowType == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.AddPwa)))
		{
			return workflowType == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.RemovePwa);
		}
		return true;
	}

	public static bool IsTenantWorkItem(Guid workflowType)
	{
		if (!(workflowType == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.ProvisionTenant)) && !(workflowType == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.DeleteTenant)))
		{
			return workflowType == SPTenantWorkManager.GetWorkItemSubType(WorkflowType.RestampTenant);
		}
		return true;
	}
}
