using System;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class ProjectSummaryLatePanel : ProjectSummaryPanelInfo
{
	protected override string CssClassForPanelTitleItemCount => "ms-psum-late ms-psum-heading-number";

	protected override string CssClassForPreviewItemCount => "ms-psum-late";

	public override string NoItemsText => StringResourceManager.GetString(LocStringId.ProjectSummary_WebPart_NoLateItems);

	public override string PanelInternalName => "LatePanel";

	public ProjectSummaryLatePanel(ProjectSummaryInfo info, ProjectSummaryPanelConfig panelConfig, string baseId)
		: base(info, panelConfig, baseId)
	{
	}

	protected override bool DoesItemBelongToPanel(SPListItem item)
	{
		if (ProjectSummaryPanelInfo.DoesItemHaveDate(item))
		{
			DateTime dateForItem = ProjectSummaryPanelInfo.GetDateForItem(item);
			if (ProjectSummaryPanelInfo.IsItemIncompleted(item))
			{
				return dateForItem < ProjectSite.SharePointToday;
			}
			return false;
		}
		return false;
	}

	protected override string GetPanelTitleLinkUrl()
	{
		if (_info.PrimaryTaskList == null)
		{
			return null;
		}
		foreach (SPView view in _info.PrimaryTaskList.Views)
		{
			if (view.Url.EndsWith("/late.aspx", StringComparison.Ordinal))
			{
				return view.ServerRelativeUrl;
			}
		}
		return null;
	}
}
