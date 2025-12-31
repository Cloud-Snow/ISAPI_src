using System.ComponentModel;
using System.ComponentModel.Design;
using System.Workflow.Activities;
using System.Workflow.ComponentModel.Design;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Represents a Windows SharePoint Services 3.0 workflow that executes activities sequentially.</summary>
[Designer(typeof(SharePointSequentialWorkflowDesigner), typeof(IRootDesigner))]
[ToolboxItem(typeof(ActivityToolboxItem))]
public class SharePointSequentialWorkflowActivity : SequentialWorkflowActivity
{
	/// <summary>Initializes a new instance of the SharePointSequentialWorkflowActivity class.</summary>
	public SharePointSequentialWorkflowActivity()
	{
		InitializeComponent();
	}

	private void InitializeComponent()
	{
		base.CanModifyActivities = true;
		base.Name = "SharePointSequentialWorkflowActivity";
		base.CanModifyActivities = false;
	}
}
