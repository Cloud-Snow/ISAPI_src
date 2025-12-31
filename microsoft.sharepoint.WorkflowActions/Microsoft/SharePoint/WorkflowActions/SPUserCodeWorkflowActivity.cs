using System;
using System.Collections;
using System.ComponentModel;
using System.Globalization;
using System.Reflection;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.UserCode;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WorkflowActions;

[ActivityValidator(typeof(SPUserCodeWorkflowActivityValidator))]
[ToolboxItem(false)]
public class SPUserCodeWorkflowActivity : CompositeActivity, IActivityEventListener<ActivityExecutionStatusChangedEventArgs>
{
	public static readonly DependencyProperty ParameterBindingsProperty = DependencyProperty.Register("ParameterBindings", typeof(WorkflowParameterBindingCollection), typeof(SPUserCodeWorkflowActivity), new PropertyMetadata(DependencyPropertyOptions.ReadOnly | DependencyPropertyOptions.Metadata, new BrowsableAttribute(browsable: false), new DesignerSerializationVisibilityAttribute(DesignerSerializationVisibility.Content)));

	public static readonly DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(SPUserCodeWorkflowActivity));

	public static readonly DependencyProperty SolutionIdProperty = DependencyProperty.Register("SolutionId", typeof(Guid), typeof(SPUserCodeWorkflowActivity));

	public static readonly DependencyProperty AssemblyNameProperty = DependencyProperty.Register("AssemblyName", typeof(string), typeof(SPUserCodeWorkflowActivity));

	public static readonly DependencyProperty ClassNameProperty = DependencyProperty.Register("ClassName", typeof(string), typeof(SPUserCodeWorkflowActivity));

	public static readonly DependencyProperty FunctionNameProperty = DependencyProperty.Register("FunctionName", typeof(string), typeof(SPUserCodeWorkflowActivity));

	public static readonly DependencyProperty OutParamsProperty = DependencyProperty.Register("OutParams", typeof(string), typeof(SPUserCodeWorkflowActivity));

	private PersistOnCloseActivity m_PersistOnCloseActivity = new PersistOnCloseActivity();

	[Browsable(false)]
	[DesignerSerializationVisibility(DesignerSerializationVisibility.Content)]
	public WorkflowParameterBindingCollection ParameterBindings => (WorkflowParameterBindingCollection)GetValue(ParameterBindingsProperty);

	[ValidationOption(ValidationOption.Required)]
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

	[ValidationOption(ValidationOption.Required)]
	public Guid SolutionId
	{
		get
		{
			return (Guid)GetValue(SolutionIdProperty);
		}
		set
		{
			SetValue(SolutionIdProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public string AssemblyName
	{
		get
		{
			return (string)GetValue(AssemblyNameProperty);
		}
		set
		{
			SetValue(AssemblyNameProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public string ClassName
	{
		get
		{
			return (string)GetValue(ClassNameProperty);
		}
		set
		{
			SetValue(ClassNameProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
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

	[ValidationOption(ValidationOption.Required)]
	public string OutParams
	{
		get
		{
			return (string)GetValue(OutParamsProperty);
		}
		set
		{
			SetValue(OutParamsProperty, value);
		}
	}

	public SPUserCodeWorkflowActivity()
	{
		SetReadOnlyPropertyValue(ParameterBindingsProperty, new WorkflowParameterBindingCollection(this));
		base.CanModifyActivities = true;
		base.Activities.Add(m_PersistOnCloseActivity);
		base.CanModifyActivities = false;
	}

	private SPUserCodeWorkflowContext MakeUserCodeContext(WorkflowContext context)
	{
		SPUserCodeWorkflowContext sPUserCodeWorkflowContext = new SPUserCodeWorkflowContext();
		sPUserCodeWorkflowContext.SiteUrl = context.Site.Url;
		sPUserCodeWorkflowContext.WebUrl = context.Web.ServerRelativeUrl;
		sPUserCodeWorkflowContext.ListId = new Guid(context.ListId);
		sPUserCodeWorkflowContext.ItemId = context.ItemId;
		sPUserCodeWorkflowContext.AssociatorUserId = context.AssociatorUser.ID;
		sPUserCodeWorkflowContext.InitiatorUserId = context.InitiatorUser.ID;
		sPUserCodeWorkflowContext.LastRunDateTime = context.LastRunDateTime;
		sPUserCodeWorkflowContext.StartedDateTime = context.StartedDateTime;
		sPUserCodeWorkflowContext.WorkflowInstanceId = context.WorkflowInstanceId;
		sPUserCodeWorkflowContext.WorkflowStatusUrl = context.WorkflowStatusUrl;
		sPUserCodeWorkflowContext.ItemName = context.ItemName;
		sPUserCodeWorkflowContext.AllowManual = context.AllowManual;
		sPUserCodeWorkflowContext.PermissionsManual = context.PermissionsManual;
		sPUserCodeWorkflowContext.AutoStartCreate = context.AutoStartCreate;
		sPUserCodeWorkflowContext.AutoStartChange = context.AutoStartChange;
		sPUserCodeWorkflowContext.AllowDefaultContentApproval = context.AllowDefaultContentApproval;
		sPUserCodeWorkflowContext.CurrentWebUrl = context.CurrentWebUrl;
		sPUserCodeWorkflowContext.CurrentItemUrl = context.CurrentItemUrl;
		return sPUserCodeWorkflowContext;
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		if (m_PersistOnCloseActivity == null)
		{
			ExecuteUserCode();
			return ActivityExecutionStatus.Closed;
		}
		m_PersistOnCloseActivity.RegisterForStatusChange(Activity.ClosedEvent, this);
		context.ExecuteActivity(m_PersistOnCloseActivity);
		return ActivityExecutionStatus.Executing;
	}

	void IActivityEventListener<ActivityExecutionStatusChangedEventArgs>.OnEvent(object sender, ActivityExecutionStatusChangedEventArgs e)
	{
		if (!(sender is ActivityExecutionContext activityExecutionContext))
		{
			string text = "Expected event sender to be an ActivityExecutionContext, but it was another type, or null.";
			ULS.SendTraceTag(1731295031u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, text);
			throw new ArgumentException(text, "sender");
		}
		if (e == null)
		{
			ULS.SendTraceTag(1731295032u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "Event is null.");
			throw new ArgumentNullException("e");
		}
		if (e.Activity != m_PersistOnCloseActivity || e.ExecutionStatus != ActivityExecutionStatus.Closed)
		{
			string text = "Shouldn't be getting this event, we didn't register for it.";
			ULS.SendTraceTag(1731295033u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, text);
			throw new ArgumentOutOfRangeException("e", text);
		}
		ExecuteUserCode();
		activityExecutionContext.CloseActivity();
	}

	private void ExecuteUserCode()
	{
		string text = SPUtility.EnsureValidString(base.Name);
		string text2 = string.Format(CultureInfo.InvariantCulture, "Cannot execute sandboxed code workflow action named \"{0}\". Invalid configuration was specified.", new object[1] { text });
		if (__Context == null)
		{
			ULS.SendTraceTag(1664707442u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, text2 + " The internal value this.__Context is null.");
			throw new InvalidOperationException(text2);
		}
		_ = SolutionId;
		if (SolutionId == Guid.Empty)
		{
			ULS.SendTraceTag(1664707443u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, text2 + " The internal value this.SolutionId is either null or Guid.Empty.");
			throw new InvalidOperationException(text2);
		}
		if (string.IsNullOrEmpty(AssemblyName))
		{
			ULS.SendTraceTag(1664707444u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, text2 + " The internal value this.AssemblyName is either null or empty.");
			throw new InvalidOperationException(text2);
		}
		if (string.IsNullOrEmpty(ClassName))
		{
			ULS.SendTraceTag(1664707445u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, text2 + " The internal value this.ClassName is either null or empty.");
			throw new InvalidOperationException(text2);
		}
		if (string.IsNullOrEmpty(FunctionName))
		{
			ULS.SendTraceTag(1664707446u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, text2 + " The internal value this.FunctionName is either null or empty.");
			throw new InvalidOperationException(text2);
		}
		SPUserSolution sPUserSolution = __Context.Site.Solutions[SolutionId];
		if (sPUserSolution == null)
		{
			throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Cannot execute the sandboxed code workflow action \"{0}\". The specified solution \"{1}\" does not exist.", new object[2] { base.Name, SolutionId }));
		}
		Guid iD = __Context.Site.ID;
		SPUserToken userToken = __Context.CurrentUser.UserToken;
		SPUserCodeWorkflowActionSandboxExecutionContext sPUserCodeWorkflowActionSandboxExecutionContext = new SPUserCodeWorkflowActionSandboxExecutionContext();
		sPUserCodeWorkflowActionSandboxExecutionContext.Context = MakeUserCodeContext(__Context);
		sPUserCodeWorkflowActionSandboxExecutionContext.Parameters = new Hashtable();
		sPUserCodeWorkflowActionSandboxExecutionContext.SolutionId = SolutionId;
		sPUserCodeWorkflowActionSandboxExecutionContext.AssemblyName = AssemblyName;
		sPUserCodeWorkflowActionSandboxExecutionContext.ClassName = ClassName;
		sPUserCodeWorkflowActionSandboxExecutionContext.FunctionName = FunctionName;
		foreach (WorkflowParameterBinding parameterBinding in ParameterBindings)
		{
			sPUserCodeWorkflowActionSandboxExecutionContext.Parameters[parameterBinding.ParameterName] = parameterBinding.Value;
		}
		Hashtable hashtable = SPUserCodeExecutionManager.Current.Execute(typeof(SPUserCodeWorkflowActionWrapper), __Context.Site, sPUserCodeWorkflowActionSandboxExecutionContext) as Hashtable;
		string text3 = $"{ClassName}.{FunctionName}, {AssemblyName}";
		bool flag = !string.IsNullOrEmpty(OutParams);
		bool flag2 = hashtable != null && hashtable.Count > 0;
		if (!flag && flag2)
		{
			ULS.SendTraceTag(1718842928u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, $"The user code workflow action \"{text}\" has no output parameters, but the user function \"{text3}\" returned a Hashtable containing values anyway.");
		}
		else if (flag && !flag2)
		{
			ULS.SendTraceTag(1718842929u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, $"The user code workflow action \"{text}\" has output parameters, but the user function \"{text3}\" didn't return a Hashtable containing values.");
		}
		else
		{
			if (!flag || !flag2)
			{
				return;
			}
			string[] array = OutParams.Split('|');
			foreach (string text4 in array)
			{
				string[] array2 = text4.Split(';');
				if (array2.Length != 2)
				{
					ULS.SendTraceTag(1718842930u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, $"OutParams property in user code workflow action \"{text}\" is formatted incorrectly: should be \"name;type|name;type|...\"");
				}
				string text5 = array2[0];
				string typeName = array2[1];
				if (ParameterBindings.Contains(text5))
				{
					WorkflowParameterBinding workflowParameterBinding = ParameterBindings[text5];
					if (!hashtable.ContainsKey(text5))
					{
						ULS.SendTraceTag(1718842931u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, $"The user code workflow action \"{text}\" defines output parameter \"{text5}\", but the user function \"{text3}\" didn't return a value for it.");
						continue;
					}
					object obj = hashtable[text5];
					Type type = Type.GetType(typeName);
					if (obj != null && !type.IsAssignableFrom(obj.GetType()))
					{
						try
						{
							obj = TypeDescriptor.GetConverter(obj).ConvertTo(obj, type);
						}
						catch (NotSupportedException)
						{
							if (obj is string)
							{
								ConstructorInfo constructor = type.GetConstructor(new Type[1] { typeof(string) });
								if (constructor != null)
								{
									obj = constructor.Invoke(new object[1] { obj });
								}
							}
						}
					}
					workflowParameterBinding.Value = obj;
				}
				else
				{
					ULS.SendTraceTag(1718842932u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, $"The user code workflow action \"{text}\" doesn't define output parameter \"{text5}\", but the user function \"{text3}\" returned a value for it anyway.");
				}
			}
		}
	}
}
