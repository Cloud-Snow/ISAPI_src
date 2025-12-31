using System;
using System.ComponentModel;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.Workflow;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(LookUpManagerOfActivityValidator))]
[ToolboxItem(typeof(ActivityToolboxItem))]
public class LookUpManagerOfActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(LookUpManagerOfActivity));

	public static DependencyProperty UserValueProperty = DependencyProperty.Register("UserValue", typeof(string), typeof(LookUpManagerOfActivity));

	public static DependencyProperty ReturnValueProperty = DependencyProperty.Register("ReturnValue", typeof(string), typeof(LookUpManagerOfActivity));

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription(SR.Ids.ContextDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public WorkflowContext __Context
	{
		get
		{
			return (WorkflowContext)GetValue(__ContextProperty);
		}
		set
		{
			SetValue(__ContextProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription(SR.Ids.UserNameDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string UserValue
	{
		get
		{
			return (string)GetValue(UserValueProperty);
		}
		set
		{
			SetValue(UserValueProperty, value);
		}
	}

	[SRDescription(SR.Ids.ReturnValueDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string ReturnValue
	{
		get
		{
			return (string)GetValue(ReturnValueProperty);
		}
		set
		{
			SetValue(ReturnValueProperty, value);
		}
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		ReturnValue = OfficeTaskHelper.GetManagerOf(__Context, UserValue);
		if (ReturnValue.Length == 0)
		{
			ISharePointService service = context.GetService<ISharePointService>();
			string description = string.Format(OfficeTaskHelper.CurrentCulture(__Context), SR.GetString(SR.Ids.GetUserProfileFailedToGetProfileForUserError, OfficeTaskHelper.CurrentUICulture(__Context)), new object[1] { UserValue });
			service.LogToHistoryList(base.WorkflowInstanceId, SPWorkflowHistoryEventType.WorkflowComment, -1, TimeSpan.MinValue, string.Empty, description, string.Empty);
		}
		return ActivityExecutionStatus.Closed;
	}
}
