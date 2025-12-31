using System;
using System.Collections;
using System.ComponentModel;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions;

/// <summary>Creates a new item in the specified list or document library.</summary>
[ActivityToolboxDisplay("VSTTSharePointItem", false)]
[ActivityValidator(typeof(CreateItemActivityValidator))]
[ToolboxBitmap(typeof(CreateItemActivity), "Resources.CreateItemActivity.bmp")]
[ToolboxItem(false)]
public class CreateItemActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(CreateItemActivity));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(CreateItemActivity));

	public static DependencyProperty ItemPropertiesProperty = DependencyProperty.Register("ItemProperties", typeof(Hashtable), typeof(CreateItemActivity));

	public static DependencyProperty OverwriteProperty = DependencyProperty.Register("Overwrite", typeof(bool), typeof(CreateItemActivity));

	public static DependencyProperty NewItemIdProperty = DependencyProperty.Register("NewItemId", typeof(int), typeof(CreateItemActivity));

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
	public string ListId
	{
		get
		{
			return (string)GetValue(ListIdProperty);
		}
		set
		{
			SetValue(ListIdProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public Hashtable ItemProperties
	{
		get
		{
			return (Hashtable)GetValue(ItemPropertiesProperty);
		}
		set
		{
			SetValue(ItemPropertiesProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Required)]
	public bool Overwrite
	{
		get
		{
			return (bool)GetValue(OverwriteProperty);
		}
		set
		{
			SetValue(OverwriteProperty, value);
		}
	}

	[ValidationOption(ValidationOption.Optional)]
	public int NewItemId
	{
		get
		{
			return (int)GetValue(NewItemIdProperty);
		}
		set
		{
			SetValue(NewItemIdProperty, value);
		}
	}

	/// <param name="serviceProvider"></param>
	protected override void Initialize(IServiceProvider serviceProvider)
	{
	}

	/// <param name="context"></param>
	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		IListItemService listItemService = (IListItemService)context.GetService(typeof(IListItemService));
		if (listItemService == null)
		{
			throw new InvalidOperationException();
		}
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		Hashtable itemProperties = ItemProperties;
		SPList sPList = __Context.Web.Lists[listGuid];
		int num = -1;
		bool flag = false;
		string text = null;
		Guid guid = Guid.NewGuid();
		if (sPList.Fields.ContainsField("GUID"))
		{
			itemProperties["GUID"] = guid;
		}
		if (sPList.BaseType == SPBaseType.DocumentLibrary)
		{
			int num2 = -1;
			text = GetRealFileName(listGuid, itemProperties);
			if (!string.IsNullOrEmpty(text))
			{
				num2 = ExistingItemId(listGuid, text);
			}
			if (num2 > 0 && Overwrite)
			{
				DoOverwrite(sPList, num2, itemProperties, listItemService);
				num = num2;
			}
			else
			{
				num = listItemService.CreateDocument(guid, listGuid, -1, itemProperties, null);
				flag = true;
			}
		}
		else
		{
			num = listItemService.CreateListItem(guid, listGuid, -1, itemProperties);
			flag = true;
		}
		if (-1 != num && flag)
		{
			__Context.CacheUnsavedListItem(sPList, num, itemProperties, text);
		}
		NewItemId = num;
		return ActivityExecutionStatus.Closed;
	}

	private void DoOverwrite(SPList theList, int itemId, Hashtable values, IListItemService hostInterface)
	{
		Guid iD = theList.ID;
		hostInterface.UpdateDocument(Guid.Empty, iD, itemId, values, overwriteFromTemplate: true, null);
		if (__Context == null || null == values)
		{
			return;
		}
		SPWeb web = __Context.Web;
		if (null != web)
		{
			IDictionaryEnumerator enumerator = values.GetEnumerator();
			while (enumerator.MoveNext())
			{
				string fieldname = enumerator.Key as string;
				__Context.CacheFieldValue(theList, itemId, fieldname, enumerator.Value);
			}
		}
	}

	private string GetRealFileName(Guid listId, Hashtable values)
	{
		object obj = values["FileLeafRef"];
		if (obj == null)
		{
			obj = values[SPBuiltInFieldId.FileLeafRef];
		}
		if (obj == null)
		{
			return null;
		}
		string fileName = obj.ToString();
		SPList theSPList = __Context.Web.Lists[listId];
		string templateName = WorkflowUtils.DetermineTemplateUrl(theSPList, values);
		return WorkflowUtils.FixFileExtension(fileName, templateName);
	}

	private int ExistingItemId(Guid listId, string realFileName)
	{
		return Helper.FindValue(__Context, listId, "FileLeafRef", realFileName);
	}

	public CreateItemActivity()
	{
	}
}
