using System.ComponentModel;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using System.Workflow.ComponentModel.Design;
using Microsoft.SharePoint.WorkflowActions;

namespace Microsoft.Office.Workflow.Actions;

[ActivityValidator(typeof(GetUserProfileActivityValidator))]
[ToolboxItem(typeof(ActivityToolboxItem))]
public class GetUserProfileActivity : Activity
{
	public static readonly DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(GetUserProfileActivity));

	public static readonly DependencyProperty FunctionNameProperty = DependencyProperty.Register("FunctionName", typeof(string), typeof(GetUserProfileActivity));

	public static readonly DependencyProperty SchemaNameProperty = DependencyProperty.Register("SchemaName", typeof(string), typeof(GetUserProfileActivity));

	public static readonly DependencyProperty PropertyNameProperty = DependencyProperty.Register("PropertyName", typeof(string), typeof(GetUserProfileActivity));

	public static readonly DependencyProperty UserProperty = DependencyProperty.Register("User", typeof(string), typeof(GetUserProfileActivity));

	public static readonly DependencyProperty ReturnValueProperty = DependencyProperty.Register("ReturnValue", typeof(object), typeof(GetUserProfileActivity));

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
	[SRDescription(SR.Ids.FunctionNameDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string FunctionName
	{
		get
		{
			return (string)GetValue(FunctionNameProperty);
		}
		set
		{
			SetValue(FunctionNameProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription(SR.Ids.SchemaNameDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string SchemaName
	{
		get
		{
			return (string)GetValue(SchemaNameProperty);
		}
		set
		{
			SetValue(SchemaNameProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription(SR.Ids.PropertyNameDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string PropertyName
	{
		get
		{
			return (string)GetValue(PropertyNameProperty);
		}
		set
		{
			SetValue(PropertyNameProperty, value);
		}
	}

	[Browsable(true)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Visible)]
	[SRDescription(SR.Ids.UserNameDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public string User
	{
		get
		{
			return (string)GetValue(UserProperty);
		}
		set
		{
			SetValue(UserProperty, value);
		}
	}

	[SRDescription(SR.Ids.ReturnValueDescription)]
	[ValidationOption(ValidationOption.Optional)]
	public object ReturnValue
	{
		get
		{
			return GetValue(ReturnValueProperty);
		}
		set
		{
			SetValue(ReturnValueProperty, value);
		}
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		switch (FunctionName)
		{
		case "GetUserProfileBool":
			ReturnValue = UserProfileHelper.GetUserProfileBool(__Context, SchemaName, PropertyName, User);
			break;
		case "GetUserProfileDate":
			ReturnValue = UserProfileHelper.GetUserProfileDate(__Context, SchemaName, PropertyName, User);
			break;
		case "GetUserProfileDateNoYear":
			ReturnValue = UserProfileHelper.GetUserProfileDateNoYear(__Context, SchemaName, PropertyName, User);
			break;
		case "GetUserProfileDateTime":
			ReturnValue = UserProfileHelper.GetUserProfileDateTime(__Context, SchemaName, PropertyName, User);
			break;
		case "GetUserProfileDouble":
			ReturnValue = UserProfileHelper.GetUserProfileDouble(__Context, SchemaName, PropertyName, User);
			break;
		case "GetUserProfileInt32":
			ReturnValue = UserProfileHelper.GetUserProfileInt32(__Context, SchemaName, PropertyName, User);
			break;
		case "GetUserProfileInt64":
			ReturnValue = UserProfileHelper.GetUserProfileInt64(__Context, SchemaName, PropertyName, User);
			break;
		case "GetUserProfilePerson":
			ReturnValue = UserProfileHelper.GetUserProfilePerson(__Context, SchemaName, PropertyName, User);
			break;
		case "GetUserProfileString":
			ReturnValue = UserProfileHelper.GetUserProfileString(__Context, SchemaName, PropertyName, User);
			break;
		default:
			ReturnValue = UserProfileHelper.GetUserProfileString(__Context, SchemaName, PropertyName, User);
			break;
		}
		return ActivityExecutionStatus.Closed;
	}
}
