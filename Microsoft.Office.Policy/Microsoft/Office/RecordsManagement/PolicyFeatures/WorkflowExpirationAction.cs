using System;
using System.Xml;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.RecordsManagement.PolicyFeatures;

internal class WorkflowExpirationAction : BaseExpirationAction
{
	protected Guid wkflTemplateGuid;

	public WorkflowExpirationAction(string workflowId)
	{
		wkflTemplateGuid = new Guid(workflowId);
	}

	protected override ExpirationPostActions RunExpirationWithPostActions(SPListItem item, XmlNode parametersData, DateTime expireDate)
	{
		SPSite site = item.Web.Site;
		SPWorkflowAssociation sPWorkflowAssociation = FindWorkflowAssociation(item);
		if (sPWorkflowAssociation == null)
		{
			throw new InvalidOperationException("The workflow with id=" + wkflTemplateGuid.ToString() + " is no longer available.");
		}
		RunWorkflow(site, item, sPWorkflowAssociation, sPWorkflowAssociation.AssociationData);
		return BaseExpirationAction.GetDefaultExpirationPostActions(item);
	}

	protected virtual SPWorkflowAssociation FindWorkflowAssociation(SPListItem item)
	{
		SPList parentList = item.ParentList;
		SPContentType contentType = item.ContentType;
		SPWorkflowAssociation sPWorkflowAssociation = null;
		foreach (SPWorkflowAssociation workflowAssociation in parentList.WorkflowAssociations)
		{
			if (workflowAssociation.Id == wkflTemplateGuid)
			{
				sPWorkflowAssociation = workflowAssociation;
				break;
			}
		}
		if (sPWorkflowAssociation == null)
		{
			foreach (SPWorkflowAssociation workflowAssociation2 in contentType.WorkflowAssociations)
			{
				if (workflowAssociation2.ParentAssociationId == wkflTemplateGuid)
				{
					sPWorkflowAssociation = workflowAssociation2;
					break;
				}
			}
		}
		return sPWorkflowAssociation;
	}

	protected virtual void RunWorkflow(SPSite site, SPListItem item, SPWorkflowAssociation wtExpire, string eventData)
	{
		SPWorkflowManager workflowManager = site.WorkflowManager;
		workflowManager.StartWorkflow(item, wtExpire, eventData, SPWorkflowRunOptions.Asynchronous);
	}
}
