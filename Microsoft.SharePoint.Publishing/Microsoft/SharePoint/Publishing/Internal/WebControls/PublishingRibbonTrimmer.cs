using System;
using System.Collections.ObjectModel;
using System.Security.Permissions;
using System.Web.UI;
using Microsoft.SharePoint.Publishing.Administration;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public sealed class PublishingRibbonTrimmer : RibbonTrimmer
{
	private Page page;

	public PublishingRibbonTrimmer(Page page, SPRibbon ribbon)
		: base(ribbon)
	{
		this.page = page;
	}

	protected override void TrimPublishTab()
	{
		bool flag = true;
		flag &= TrimPublishingGroup();
		flag &= TrimWorkflowGroup();
		flag &= TrimVariationsGroup();
		if (flag & TrimTranslationGroup())
		{
			base.Ribbon.TrimById("Ribbon.PublishTab", "PublishTabTrimmingVisibilityContext");
		}
	}

	private bool TrimVariationsGroup()
	{
		bool result = true;
		SPContext current = SPContext.Current;
		if (current != null)
		{
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(ConsoleUtilities.ContextualWeb);
			if (!publishingWeb.IsInVariationHierarchy)
			{
				base.Ribbon.TrimById("Ribbon.PublishTab.Variations", "WSSPageStateVisibilityContext");
			}
			else
			{
				result = false;
			}
		}
		else
		{
			result = false;
		}
		return result;
	}

	private bool TrimTranslationGroup()
	{
		bool result = true;
		SPContext current = SPContext.Current;
		if (current != null)
		{
			PublishingWeb publishingWeb = PublishingWeb.GetPublishingWeb(ConsoleUtilities.ContextualWeb);
			if (publishingWeb == null || publishingWeb.Label == null || publishingWeb.Label.TranslationSettings == null || (!publishingWeb.Label.TranslationSettings.IsHumanTranslationEnabled && !publishingWeb.Label.TranslationSettings.IsMachineTranslationEnabled))
			{
				base.Ribbon.TrimById("Ribbon.PublishTab.Translation", "WSSPageStateVisibilityContext");
			}
			else
			{
				result = false;
			}
		}
		else
		{
			result = false;
		}
		return result;
	}

	protected override bool TrimPublishingGroup()
	{
		base.Ribbon.TrimById("Ribbon.PublishTab.Workflow.ManageWorkflow", "WSSPageStateVisibilityContext");
		bool flag = true;
		flag &= base.TrimPublishingGroup();
		AuthoringStates currentState = ConsoleNode.CurrentState(page);
		if (ConsoleNode.IsValidStateForNode(AuthoringStates.IsSchedulingEnabledFalse, currentState))
		{
			base.Ribbon.TrimById("Ribbon.PublishTab.Publishing.Schedule", "WSSPageStateVisibilityContext");
		}
		else
		{
			flag = false;
		}
		SPContext current = SPContext.Current;
		if (current != null)
		{
			Collection<Guid> enabledQuickDeployJobsForSite = ContentDeploymentJob.GetEnabledQuickDeployJobsForSite(current.Site);
			if (enabledQuickDeployJobsForSite == null || enabledQuickDeployJobsForSite.Count == 0)
			{
				base.Ribbon.TrimById("Ribbon.PublishTab.Publishing.QuickDeploy", "WSSPageStateVisibilityContext");
			}
			else
			{
				flag = false;
			}
		}
		else
		{
			flag = false;
		}
		return flag;
	}

	protected override bool TrimWorkflowGroup()
	{
		bool result = true;
		ICachedListItem contextualListItemCached = ConsoleUtilities.ContextualListItemCached;
		if (contextualListItemCached != null && contextualListItemCached.ParentList != null && contextualListItemCached.ParentList.WorkflowAssociationsCount > 0 && ConsoleUtilities.CheckPermissions(SPBasePermissions.EditListItems))
		{
			result = false;
		}
		else
		{
			base.Ribbon.TrimById("Ribbon.PublishTab.Workflow", "WSSPageStateVisibilityContext");
		}
		return result;
	}
}
