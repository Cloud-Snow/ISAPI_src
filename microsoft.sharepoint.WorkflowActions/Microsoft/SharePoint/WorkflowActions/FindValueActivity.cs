using System;
using System.ComponentModel;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Used to find the Windows SharePoint Services 3.0 list item where a specified value is found. </summary>
[ActivityValidator(typeof(FindValueActivityValidator))]
[ToolboxItem(false)]
public class FindValueActivity : Activity, IDynamicPropertyTypeProvider
{
	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.FindValueActivity.ReturnValue" /> property.</summary>
	public static DependencyProperty ReturnValueProperty = DependencyProperty.Register("ReturnValue", typeof(int), typeof(FindValueActivity));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.FindValueActivity.__Context" /> property.</summary>
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(FindValueActivity));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.FindValueActivity.ExternalListId" /> property.</summary>
	public static DependencyProperty ExternalListIdProperty = DependencyProperty.Register("ExternalListId", typeof(string), typeof(FindValueActivity));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.FindValueActivity.ExternalFieldName" /> property.</summary>
	public static DependencyProperty ExternalFieldNameProperty = DependencyProperty.Register("ExternalFieldName", typeof(string), typeof(FindValueActivity));

	/// <summary>The DependencyProperty object that promotes the <see cref="P:Microsoft.SharePoint.WorkflowActions.FindValueActivity.FindValue" /> property.</summary>
	public static DependencyProperty FindValueProperty = DependencyProperty.Register("FindValue", typeof(object), typeof(FindValueActivity));

	private string valuetype = null;

	/// <summary>Gets or sets the Windows SharePoint Services 3.0 list item identifier (ID) that indicates where the <see cref="FindValue" /> property was located.</summary>
	/// <returns>The ID of the list item where the stated value was found.</returns>
	[ValidationOption(ValidationOption.Required)]
	public int ReturnValue
	{
		get
		{
			return (int)GetValue(ReturnValueProperty);
		}
		set
		{
			SetValue(ReturnValueProperty, value);
		}
	}

	/// <summary>Gets or sets the <see cref="WorkflowContext" /> from which the FindValueActivity property can extract information about the active workflow instance.</summary>
	/// <returns>A WorkflowContext object that contains information and properties about the active workflow instance.</returns>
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

	/// <summary>Gets or sets the ExternalListId from which the field and value will be retrieved.</summary>
	/// <returns>The Windows SharePoint Services 3.0 list identifier (ID).</returns>
	[ValidationOption(ValidationOption.Required)]
	public string ExternalListId
	{
		get
		{
			return (string)GetValue(ExternalListIdProperty);
		}
		set
		{
			SetValue(ExternalListIdProperty, value);
		}
	}

	/// <summary>Gets or sets the ExternalFieldName of the Windows SharePoint Services 3.0 list from which the value will be retrieved.</summary>
	/// <returns>The Windows SharePoint Services 3.0 field name.</returns>
	[ValidationOption(ValidationOption.Required)]
	public string ExternalFieldName
	{
		get
		{
			return (string)GetValue(ExternalFieldNameProperty);
		}
		set
		{
			SetValue(ExternalFieldNameProperty, value);
		}
	}

	/// <summary>Gets or sets the object that contains the value that the <see cref="FindValue" /> method will search for.</summary>
	/// <returns>The value to find in the Windows SharePoint Services 3.0 list.</returns>
	[ValidationOption(ValidationOption.None)]
	public object FindValue
	{
		get
		{
			return GetValue(FindValueProperty);
		}
		set
		{
			SetValue(FindValueProperty, value);
		}
	}

	/// <summary>Gets or set the property type of the <see cref="FindValue" /> property.</summary>
	/// <returns>The type of property that is set in the <see cref="FindValue" /> class.</returns>
	[ValidationOption(ValidationOption.Required)]
	public string ValueType
	{
		get
		{
			return valuetype;
		}
		set
		{
			if (!base.DesignMode)
			{
				throw new InvalidOperationException();
			}
			valuetype = value;
		}
	}

	/// <summary>Returns the Type of the specified property and service.</summary>
	/// <returns>The Type for the property whose name is passed as the <paramref name="propertyName" /> parameter.</returns>
	/// <param name="serviceProvider">An object that implements IServiceProvider to provide access to design time services if they are required.</param>
	/// <param name="propertyName">The name of the property.</param>
	Type IDynamicPropertyTypeProvider.GetPropertyType(IServiceProvider serviceProvider, string propertyName)
	{
		if (propertyName == null)
		{
			throw new ArgumentNullException("propertyName");
		}
		if (propertyName == "FindValue" && serviceProvider != null)
		{
			ITypeProvider typeProvider = (ITypeProvider)serviceProvider.GetService(typeof(ITypeProvider));
			if (typeProvider == null)
			{
				throw new InvalidOperationException();
			}
			if (ValueType != null && ValueType.Length > 0)
			{
				return typeProvider.GetType(ValueType, throwOnError: false);
			}
		}
		return null;
	}

	/// <summary>Returns the access type for the specified property.</summary>
	/// <returns>An AccessTypes enumeration value that denotes the access level of the property.</returns>
	/// <param name="serviceProvider">An object that implements the IServiceProvider Interface  value that provides access to design time services if they are needed.</param>
	/// <param name="propertyName">The name of the property.</param>
	AccessTypes IDynamicPropertyTypeProvider.GetAccessType(IServiceProvider serviceProvider, string propertyName)
	{
		if (propertyName == null)
		{
			throw new ArgumentNullException("propertyName");
		}
		if (serviceProvider == null)
		{
			throw new ArgumentNullException("serviceProvider");
		}
		return AccessTypes.Read;
	}

	/// <summary>Called by the workflow runtime to execute the activity.</summary>
	/// <returns>The ActivityExecutionStatus of the active workflow task, which determines whether the workflow activity continues to be executed or transitions to the closed state.</returns>
	/// <param name="context">The ActivityExecutionContext that is associated with this Activity and execution.</param>
	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		int returnValue = Helper.FindValue(__Context, ExternalListId, ExternalFieldName, FindValue);
		ReturnValue = returnValue;
		return ActivityExecutionStatus.Closed;
	}

	/// <summary>Initializes a new instance of the FindValueActivity class.</summary>
	public FindValueActivity()
	{
	}
}
