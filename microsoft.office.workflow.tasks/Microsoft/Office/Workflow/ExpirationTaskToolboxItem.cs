using System;
using System.ComponentModel;
using System.ComponentModel.Design;
using System.Runtime.Serialization;
using System.Workflow.Activities;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow;

[Serializable]
internal sealed class ExpirationTaskToolboxItem : ActivityToolboxItem
{
	public ExpirationTaskToolboxItem(Type type)
		: base(type)
	{
	}

	private ExpirationTaskToolboxItem(SerializationInfo info, StreamingContext context)
	{
		Deserialize(info, context);
	}

	protected override IComponent[] CreateComponentsCore(IDesignerHost designerHost)
	{
		CompositeActivity compositeActivity = new ExpirationTask();
		compositeActivity.Name = "ExpirationTask";
		compositeActivity.Activities.Add(new CreateTask());
		CompositeActivity compositeActivity2 = new WhileActivity();
		compositeActivity.Activities.Add(compositeActivity2);
		CompositeActivity compositeActivity3 = new ConditionedActivityGroup();
		compositeActivity3.Activities.Add(new OnTaskDeleted());
		compositeActivity3.Activities.Add(new OnTaskChanged());
		compositeActivity2.Activities.Add(compositeActivity3);
		compositeActivity.Activities.Add(new DeleteTask());
		return new IComponent[1] { compositeActivity };
	}
}
