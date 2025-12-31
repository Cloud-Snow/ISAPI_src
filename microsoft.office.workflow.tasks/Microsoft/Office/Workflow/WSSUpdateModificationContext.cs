using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.Office.Workflow;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[ToolboxItem(false)]
public sealed class WSSUpdateModificationContext : Activity
{
	private static DependencyProperty ModificationIdProperty = DependencyProperty.Register("ModificationId", typeof(Guid), typeof(WSSUpdateModificationContext));

	private static DependencyProperty ContextDataProperty = DependencyProperty.Register("ContextData", typeof(string), typeof(WSSUpdateModificationContext));

	[ValidationOption(ValidationOption.Required)]
	public Guid ModificationId
	{
		get
		{
			return (Guid)GetValue(ModificationIdProperty);
		}
		set
		{
			SetValue(ModificationIdProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public string ContextData
	{
		get
		{
			return (string)GetValue(ContextDataProperty);
		}
		set
		{
			SetValue(ContextDataProperty, value);
		}
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext provider)
	{
		if (provider == null)
		{
			throw new InvalidOperationException();
		}
		if (!(provider.GetService(typeof(IWorkflowModificationService)) is IWorkflowModificationService workflowModificationService))
		{
			throw new InvalidOperationException();
		}
		workflowModificationService.EnableWorkflowModification(ModificationId, ContextData);
		base.Execute(provider);
		return ActivityExecutionStatus.Closed;
	}
}
