using System;
using System.Collections;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions.WithKey;

[ActivityToolboxDisplay("VSTTSharePointItem", true)]
[ActivityValidator(typeof(CreateItemActivityValidator))]
[ToolboxBitmap(typeof(CreateItemActivity), "Resources.CreateItemActivity.bmp")]
public class CreateItemActivity : Activity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(CreateItemActivity));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(CreateItemActivity));

	public static DependencyProperty ItemPropertiesProperty = DependencyProperty.Register("ItemProperties", typeof(Hashtable), typeof(CreateItemActivity));

	public static DependencyProperty OverwriteProperty = DependencyProperty.Register("Overwrite", typeof(bool), typeof(CreateItemActivity));

	public static DependencyProperty NewItemIdProperty = DependencyProperty.Register("NewItemId", typeof(SPItemKey), typeof(CreateItemActivity));

	[SRDescription("ContextDesc")]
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

	[SRDescription("CreateItemListIdDesc")]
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

	[SRDescription("ItemPropertiesDesc")]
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

	[SRDescription("OverwriteDesc")]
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

	[SRDescription("CreateItemNewItemIdDesc")]
	[ValidationOption(ValidationOption.Required)]
	public SPItemKey NewItemId
	{
		get
		{
			return (SPItemKey)GetValue(NewItemIdProperty);
		}
		set
		{
			SetValue(NewItemIdProperty, value);
		}
	}

	protected override void Initialize(IServiceProvider serviceProvider)
	{
	}

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext context)
	{
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		SPList sPList = __Context.Web.Lists[listGuid];
		Hashtable itemProperties = ItemProperties;
		SPItemKey sPItemKey = SPItemKey.Empty;
		bool flag = false;
		string text = null;
		Guid guid = Guid.NewGuid();
		if (sPList.Fields.ContainsField("GUID"))
		{
			itemProperties["GUID"] = guid;
		}
		if (sPList.BaseType == SPBaseType.DocumentLibrary)
		{
			IListItemService listItemService = (IListItemService)context.GetService(typeof(IListItemService));
			if (listItemService == null)
			{
				throw new InvalidOperationException();
			}
			int num = -1;
			text = GetRealFileName(listGuid, itemProperties);
			if (!string.IsNullOrEmpty(text))
			{
				num = ExistingItemId(listGuid, text);
			}
			if (num > 0 && Overwrite)
			{
				DoOverwrite(sPList, num, itemProperties, listItemService);
				sPItemKey.Id = num;
			}
			else
			{
				int id = listItemService.CreateDocument(guid, listGuid, -1, itemProperties, null);
				sPItemKey.Id = id;
				flag = true;
			}
		}
		else
		{
			IListItemByKeyService listItemByKeyService = (IListItemByKeyService)context.GetService(typeof(IListItemByKeyService));
			if (listItemByKeyService == null)
			{
				throw new InvalidOperationException();
			}
			if (sPList.HasExternalDataSource)
			{
				base.UserData[typeof(PersistOnCloseAttribute)] = true;
			}
			sPItemKey = listItemByKeyService.CreateListItem(guid, listGuid, sPItemKey, itemProperties);
			flag = true;
		}
		if (!SPItemKey.IsEmpty(sPItemKey) && flag)
		{
			if (!itemProperties.ContainsKey("ContentTypeId"))
			{
				SPContentTypeId defaultContentTypeId = Helper.GetDefaultContentTypeId(sPList);
				if (defaultContentTypeId != SPContentTypeId.Empty)
				{
					itemProperties["ContentTypeId"] = defaultContentTypeId;
				}
			}
			__Context.CacheUnsavedListItem(sPList, sPItemKey, itemProperties, text);
		}
		NewItemId = sPItemKey;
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
