using System;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Design;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Exposes the properties and methods of the SequentialWorfklowRootDesigner base class to Windows SharePoint Services.</summary>
public class SharePointSequentialWorkflowDesigner : SequentialWorkflowRootDesigner
{
	/// <summary>Initializes the designer with the specified activity</summary>
	/// <param name="activity">The workflow Activity object that is used to initialize the designer.</param>
	protected override void Initialize(Activity activity)
	{
		base.Initialize(activity);
		Header.Text = "SharePoint Sequential Workflow";
		HelpText = "Place OnWorkflowActivated activity here.";
		InitToolbox.InitBox(activity);
	}

	/// <summary>Returns a value that indicates whether the specified activity type is supported if the activity designer is a root designer.</summary>
	/// <returns>true if <paramref name="activity type" /> is a supported activity; otherwise, the value is false.</returns>
	/// <param name="activityType">The type of the activity to check.</param>
	protected override bool IsSupportedActivityType(Type activityType)
	{
		return base.IsSupportedActivityType(activityType);
	}

	/// <summary>Initializes a new instance of the SharePointSequentialWorkflowDesigner class.</summary>
	public SharePointSequentialWorkflowDesigner()
	{
	}
}
