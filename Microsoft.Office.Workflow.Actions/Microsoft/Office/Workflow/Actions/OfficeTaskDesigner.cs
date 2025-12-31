using System;
using System.Collections.ObjectModel;
using System.ComponentModel.Design;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Design;

namespace Microsoft.Office.Workflow.Actions;

internal class OfficeTaskDesigner : ParallelActivityDesigner
{
	private ActivityDesignerVerbCollection designerVerbs;

	protected override ActivityDesignerVerbCollection Verbs
	{
		get
		{
			ActivityDesignerVerbCollection activityDesignerVerbCollection = new ActivityDesignerVerbCollection();
			activityDesignerVerbCollection.AddRange(base.Verbs);
			if (designerVerbs == null)
			{
				designerVerbs = new ActivityDesignerVerbCollection();
			}
			activityDesignerVerbCollection.AddRange(designerVerbs);
			activityDesignerVerbCollection.RemoveAt(0);
			return activityDesignerVerbCollection;
		}
	}

	public override bool CanRemoveActivities(ReadOnlyCollection<Activity> activitiesToRemove)
	{
		if (activitiesToRemove == null)
		{
			throw new ArgumentNullException("activitiesToRemove");
		}
		return AllowModifyWithActivities(activitiesToRemove);
	}

	public override bool CanMoveActivities(HitTestInfo moveLocation, ReadOnlyCollection<Activity> activitiesToMove)
	{
		if (moveLocation == null)
		{
			throw new ArgumentNullException("moveLocation");
		}
		if (activitiesToMove == null)
		{
			throw new ArgumentNullException("activitiesToMove");
		}
		return AllowModifyWithActivities(activitiesToMove);
	}

	private bool AllowModifyWithActivities(ReadOnlyCollection<Activity> activities)
	{
		if (!base.IsEditable)
		{
			return false;
		}
		foreach (Activity activity in activities)
		{
			ActivityDesigner designer = GetDesigner(activity);
			if (designer == null || designer.IsLocked)
			{
				return false;
			}
		}
		return true;
	}

	internal static ActivityDesigner GetDesigner(Activity activity)
	{
		ActivityDesigner result = null;
		if (activity != null && activity.Site != null && activity.Site.GetService(typeof(IDesignerHost)) is IDesignerHost designerHost)
		{
			result = designerHost.GetDesigner(activity) as ActivityDesigner;
		}
		return result;
	}
}
