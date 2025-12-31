using System;
using System.Collections;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Sets the specified list field to the specified value.</summary>
[ActivityToolboxDisplay("VSTTSharePointItem", false)]
[ActivityValidator(typeof(SetFieldActivityValidator))]
[ToolboxBitmap(typeof(SetFieldActivity), "Resources.SetFieldActivity.bmp")]
[ToolboxItem(false)]
public class SetFieldActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(SetFieldActivity));

	public static DependencyProperty __ListIdProperty = DependencyProperty.Register("__ListId", typeof(string), typeof(SetFieldActivity));

	public static DependencyProperty __ListItemProperty = DependencyProperty.Register("__ListItem", typeof(int), typeof(SetFieldActivity));

	public static DependencyProperty FieldNameProperty = DependencyProperty.Register("FieldName", typeof(string), typeof(SetFieldActivity));

	public static DependencyProperty ValueProperty = DependencyProperty.Register("Value", typeof(object), typeof(SetFieldActivity));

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
	public string __ListId
	{
		get
		{
			return (string)GetValue(__ListIdProperty);
		}
		set
		{
			SetValue(__ListIdProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public int __ListItem
	{
		get
		{
			return (int)GetValue(__ListItemProperty);
		}
		set
		{
			SetValue(__ListItemProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public string FieldName
	{
		get
		{
			return (string)GetValue(FieldNameProperty);
		}
		set
		{
			SetValue(FieldNameProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public object Value
	{
		get
		{
			return GetValue(ValueProperty);
		}
		set
		{
			SetValue(ValueProperty, value);
		}
	}

	/// <param name="provider"></param>
	protected override ActivityExecutionStatus Execute(ActivityExecutionContext provider)
	{
		IListItemService listItemService = (IListItemService)provider.GetService(typeof(IListItemService));
		if (listItemService == null)
		{
			throw new InvalidOperationException();
		}
		Guid listGuid = Helper.GetListGuid(__Context, __ListId);
		int _ListItem = __ListItem;
		string fieldName = FieldName;
		Hashtable hashtable = new Hashtable();
		object obj = Value;
		if (Contact.IsPersonXml(obj))
		{
			SPFieldType fieldType = Helper.GetFieldType(__Context, listGuid, fieldName);
			if (fieldType == SPFieldType.User)
			{
				obj = Contact.GetSharePointUserStringFromPersonXml((string)obj, __Context.Web);
			}
		}
		hashtable.Add(fieldName, obj);
		ActivityHelper.DoCorrectUpdateMethod(__Context, _ListItem, listGuid, hashtable, listItemService);
		if (null != __Context)
		{
			SPWeb web = __Context.Web;
			if (null != web)
			{
				SPList list = web.Lists[listGuid];
				__Context.CacheFieldValue(list, _ListItem, fieldName, obj);
			}
		}
		return ActivityExecutionStatus.Closed;
	}

	public SetFieldActivity()
	{
	}
}
