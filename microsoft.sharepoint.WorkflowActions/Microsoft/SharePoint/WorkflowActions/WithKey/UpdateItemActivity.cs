using System;
using System.Collections;
using System.Drawing;
using System.Workflow.ComponentModel;
using System.Workflow.ComponentModel.Compiler;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Workflow;

namespace Microsoft.SharePoint.WorkflowActions.WithKey;

[ActivityToolboxDisplay("VSTTSharePointItem", true)]
[ActivityValidator(typeof(UpdateItemActivityValidator))]
[ToolboxBitmap(typeof(UpdateItemActivity), "Resources.UpdateItemActivity.bmp")]
public class UpdateItemActivity : WaitForDocumentUnlockActivity
{
	public static DependencyProperty __ContextProperty = DependencyProperty.Register("__Context", typeof(WorkflowContext), typeof(UpdateItemActivity));

	public static DependencyProperty ListIdProperty = DependencyProperty.Register("ListId", typeof(string), typeof(UpdateItemActivity));

	public static DependencyProperty ListItemProperty = DependencyProperty.Register("ListItem", typeof(SPItemKey), typeof(UpdateItemActivity));

	public static DependencyProperty ItemPropertiesProperty = DependencyProperty.Register("ItemProperties", typeof(Hashtable), typeof(UpdateItemActivity));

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

	[SRDescription("UpdateItemListIdDesc")]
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

	[SRDescription("UpdateListItemDesc")]
	[ValidationOption(ValidationOption.Required)]
	public SPItemKey ListItem
	{
		get
		{
			return (SPItemKey)GetValue(ListItemProperty);
		}
		set
		{
			SetValue(ListItemProperty, value);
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

	protected override ActivityExecutionStatus Execute(ActivityExecutionContext provider)
	{
		if (null == provider)
		{
			throw new ArgumentNullException("provider");
		}
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		Initialize(__Context, listGuid, ListItem);
		SPList sPList = __Context.Web.Lists[listGuid];
		if (sPList.HasExternalDataSource)
		{
			ActivityExecutionStatus result;
			using (new SPServiceContextNoHttpScope(SPServiceContext.GetContext(sPList.ParentWeb.Site)))
			{
				if (!BdcClientUtil.CheckSupportedAuthConfiguration(sPList.DataSource.LobSystemInstance))
				{
					ULS.SendTraceTag(1731604588u, ULSCat.msoulscat_WSS_Workflow, ULSTraceLevel.Medium, "The security configuration of the LobSystemInstance does not permit running a workflow activity. Use Secure Store credentials for this LobSystemInstance to enable this scenario.");
					throw new NotSupportedException();
				}
				result = base.Execute(provider);
			}
			return result;
		}
		return base.Execute(provider);
	}

	protected override void DoUpdate(ActivityExecutionContext provider)
	{
		if (null == provider)
		{
			throw new ArgumentNullException("provider");
		}
		IListItemService listItemService = (IListItemService)provider.GetService(typeof(IListItemService));
		if (listItemService == null)
		{
			throw new InvalidOperationException();
		}
		Guid listGuid = Helper.GetListGuid(__Context, ListId);
		SPItemKey listItem = ListItem;
		Hashtable hashtable = new Hashtable();
		foreach (DictionaryEntry itemProperty in ItemProperties)
		{
			object obj = itemProperty.Value;
			string text = itemProperty.Key as string;
			if (!string.IsNullOrEmpty(text) && Contact.IsPersonXml(obj))
			{
				SPFieldType fieldType = Helper.GetFieldType(__Context, listGuid, text);
				if (fieldType == SPFieldType.User)
				{
					obj = Contact.GetSharePointUserStringFromPersonXml((string)obj, __Context.Web);
				}
			}
			hashtable[itemProperty.Key] = obj;
		}
		ActivityHelper.DoCorrectUpdateMethod(__Context, listItem, listGuid, hashtable, listItemService);
		if (__Context == null || null == hashtable)
		{
			return;
		}
		SPWeb web = __Context.Web;
		if (null != web)
		{
			SPList sPList = web.Lists[listGuid];
			IDictionaryEnumerator enumerator = hashtable.GetEnumerator();
			while (enumerator.MoveNext())
			{
				string fieldname = enumerator.Key as string;
				__Context.CacheFieldValue(sPList, listItem, fieldname, enumerator.Value);
			}
			if (sPList.HasExternalDataSource)
			{
				base.UserData[typeof(PersistOnCloseAttribute)] = true;
			}
		}
	}

	public UpdateItemActivity()
	{
	}
}
