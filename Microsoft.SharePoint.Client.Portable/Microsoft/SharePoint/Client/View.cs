using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.View", ServerTypeId = "{2399f45d-1784-4965-9a5f-a3415790a0d0}")]
public class View : ClientObject
{
	[Remote]
	public string Aggregations
	{
		get
		{
			CheckUninitializedProperty("Aggregations");
			return (string)base.ObjectData.Properties["Aggregations"];
		}
		set
		{
			base.ObjectData.Properties["Aggregations"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Aggregations", value));
			}
		}
	}

	[Remote]
	public string AggregationsStatus
	{
		get
		{
			CheckUninitializedProperty("AggregationsStatus");
			return (string)base.ObjectData.Properties["AggregationsStatus"];
		}
		set
		{
			base.ObjectData.Properties["AggregationsStatus"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AggregationsStatus", value));
			}
		}
	}

	[Remote]
	public string BaseViewId
	{
		get
		{
			CheckUninitializedProperty("BaseViewId");
			return (string)base.ObjectData.Properties["BaseViewId"];
		}
	}

	[Remote]
	public ContentTypeId ContentTypeId
	{
		get
		{
			CheckUninitializedProperty("ContentTypeId");
			return (ContentTypeId)base.ObjectData.Properties["ContentTypeId"];
		}
		set
		{
			if (base.Context.ValidateOnClient && value != null && value.StringValue == null)
			{
				throw ClientUtility.CreateArgumentNullException("value.StringValue");
			}
			base.ObjectData.Properties["ContentTypeId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ContentTypeId", value));
			}
		}
	}

	[Remote]
	public bool DefaultView
	{
		get
		{
			CheckUninitializedProperty("DefaultView");
			return (bool)base.ObjectData.Properties["DefaultView"];
		}
		set
		{
			base.ObjectData.Properties["DefaultView"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultView", value));
			}
		}
	}

	[Remote]
	public bool DefaultViewForContentType
	{
		get
		{
			CheckUninitializedProperty("DefaultViewForContentType");
			return (bool)base.ObjectData.Properties["DefaultViewForContentType"];
		}
		set
		{
			base.ObjectData.Properties["DefaultViewForContentType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultViewForContentType", value));
			}
		}
	}

	[Remote]
	public bool EditorModified
	{
		get
		{
			CheckUninitializedProperty("EditorModified");
			return (bool)base.ObjectData.Properties["EditorModified"];
		}
		set
		{
			base.ObjectData.Properties["EditorModified"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EditorModified", value));
			}
		}
	}

	[Remote]
	public string Formats
	{
		get
		{
			CheckUninitializedProperty("Formats");
			return (string)base.ObjectData.Properties["Formats"];
		}
		set
		{
			base.ObjectData.Properties["Formats"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Formats", value));
			}
		}
	}

	[Remote]
	public bool Hidden
	{
		get
		{
			CheckUninitializedProperty("Hidden");
			return (bool)base.ObjectData.Properties["Hidden"];
		}
		set
		{
			base.ObjectData.Properties["Hidden"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Hidden", value));
			}
		}
	}

	[Remote]
	public string HtmlSchemaXml
	{
		get
		{
			CheckUninitializedProperty("HtmlSchemaXml");
			return (string)base.ObjectData.Properties["HtmlSchemaXml"];
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public string ImageUrl
	{
		get
		{
			CheckUninitializedProperty("ImageUrl");
			return (string)base.ObjectData.Properties["ImageUrl"];
		}
	}

	[Remote]
	public bool IncludeRootFolder
	{
		get
		{
			CheckUninitializedProperty("IncludeRootFolder");
			return (bool)base.ObjectData.Properties["IncludeRootFolder"];
		}
		set
		{
			base.ObjectData.Properties["IncludeRootFolder"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IncludeRootFolder", value));
			}
		}
	}

	[Remote]
	public string ViewJoins
	{
		get
		{
			CheckUninitializedProperty("ViewJoins");
			return (string)base.ObjectData.Properties["ViewJoins"];
		}
		set
		{
			base.ObjectData.Properties["ViewJoins"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ViewJoins", value));
			}
		}
	}

	[Remote]
	public string JSLink
	{
		get
		{
			CheckUninitializedProperty("JSLink");
			return (string)base.ObjectData.Properties["JSLink"];
		}
		set
		{
			base.ObjectData.Properties["JSLink"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "JSLink", value));
			}
		}
	}

	[Remote]
	public string ListViewXml
	{
		get
		{
			CheckUninitializedProperty("ListViewXml");
			return (string)base.ObjectData.Properties["ListViewXml"];
		}
		set
		{
			base.ObjectData.Properties["ListViewXml"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ListViewXml", value));
			}
		}
	}

	[Remote]
	public string Method
	{
		get
		{
			CheckUninitializedProperty("Method");
			return (string)base.ObjectData.Properties["Method"];
		}
		set
		{
			base.ObjectData.Properties["Method"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Method", value));
			}
		}
	}

	[Remote]
	public bool MobileDefaultView
	{
		get
		{
			CheckUninitializedProperty("MobileDefaultView");
			return (bool)base.ObjectData.Properties["MobileDefaultView"];
		}
		set
		{
			base.ObjectData.Properties["MobileDefaultView"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MobileDefaultView", value));
			}
		}
	}

	[Remote]
	public bool MobileView
	{
		get
		{
			CheckUninitializedProperty("MobileView");
			return (bool)base.ObjectData.Properties["MobileView"];
		}
		set
		{
			base.ObjectData.Properties["MobileView"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MobileView", value));
			}
		}
	}

	[Remote]
	public string ModerationType
	{
		get
		{
			CheckUninitializedProperty("ModerationType");
			return (string)base.ObjectData.Properties["ModerationType"];
		}
	}

	[Remote]
	public bool OrderedView
	{
		get
		{
			CheckUninitializedProperty("OrderedView");
			return (bool)base.ObjectData.Properties["OrderedView"];
		}
	}

	[Remote]
	public bool Paged
	{
		get
		{
			CheckUninitializedProperty("Paged");
			return (bool)base.ObjectData.Properties["Paged"];
		}
		set
		{
			base.ObjectData.Properties["Paged"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Paged", value));
			}
		}
	}

	[Remote]
	public bool PersonalView
	{
		get
		{
			CheckUninitializedProperty("PersonalView");
			return (bool)base.ObjectData.Properties["PersonalView"];
		}
	}

	[Remote]
	public string ViewProjectedFields
	{
		get
		{
			CheckUninitializedProperty("ViewProjectedFields");
			return (string)base.ObjectData.Properties["ViewProjectedFields"];
		}
		set
		{
			base.ObjectData.Properties["ViewProjectedFields"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ViewProjectedFields", value));
			}
		}
	}

	[Remote]
	public string ViewQuery
	{
		get
		{
			CheckUninitializedProperty("ViewQuery");
			return (string)base.ObjectData.Properties["ViewQuery"];
		}
		set
		{
			base.ObjectData.Properties["ViewQuery"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ViewQuery", value));
			}
		}
	}

	[Remote]
	public bool ReadOnlyView
	{
		get
		{
			CheckUninitializedProperty("ReadOnlyView");
			return (bool)base.ObjectData.Properties["ReadOnlyView"];
		}
	}

	[Remote]
	public bool RequiresClientIntegration
	{
		get
		{
			CheckUninitializedProperty("RequiresClientIntegration");
			return (bool)base.ObjectData.Properties["RequiresClientIntegration"];
		}
	}

	[Remote]
	public uint RowLimit
	{
		get
		{
			CheckUninitializedProperty("RowLimit");
			return (uint)base.ObjectData.Properties["RowLimit"];
		}
		set
		{
			if (base.Context.ValidateOnClient && value > int.MaxValue)
			{
				throw ClientUtility.CreateArgumentException("value");
			}
			base.ObjectData.Properties["RowLimit"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RowLimit", value));
			}
		}
	}

	[Remote]
	public ViewScope Scope
	{
		get
		{
			CheckUninitializedProperty("Scope");
			return (ViewScope)base.ObjectData.Properties["Scope"];
		}
		set
		{
			base.ObjectData.Properties["Scope"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Scope", value));
			}
		}
	}

	[Remote]
	public string ServerRelativeUrl
	{
		get
		{
			CheckUninitializedProperty("ServerRelativeUrl");
			return (string)base.ObjectData.Properties["ServerRelativeUrl"];
		}
	}

	[Remote]
	public string StyleId
	{
		get
		{
			CheckUninitializedProperty("StyleId");
			return (string)base.ObjectData.Properties["StyleId"];
		}
	}

	[Remote]
	public bool Threaded
	{
		get
		{
			CheckUninitializedProperty("Threaded");
			return (bool)base.ObjectData.Properties["Threaded"];
		}
	}

	[Remote]
	public string Title
	{
		get
		{
			CheckUninitializedProperty("Title");
			return (string)base.ObjectData.Properties["Title"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value == null)
				{
					throw ClientUtility.CreateArgumentNullException("value");
				}
				if (value != null && value.Length > 255)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["Title"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Title", value));
			}
		}
	}

	[Remote]
	public string Toolbar
	{
		get
		{
			CheckUninitializedProperty("Toolbar");
			return (string)base.ObjectData.Properties["Toolbar"];
		}
		set
		{
			base.ObjectData.Properties["Toolbar"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Toolbar", value));
			}
		}
	}

	[Remote]
	public string ToolbarTemplateName
	{
		get
		{
			CheckUninitializedProperty("ToolbarTemplateName");
			return (string)base.ObjectData.Properties["ToolbarTemplateName"];
		}
	}

	[Remote]
	public string ViewType
	{
		get
		{
			CheckUninitializedProperty("ViewType");
			return (string)base.ObjectData.Properties["ViewType"];
		}
	}

	[Remote]
	public string ViewData
	{
		get
		{
			CheckUninitializedProperty("ViewData");
			return (string)base.ObjectData.Properties["ViewData"];
		}
		set
		{
			base.ObjectData.Properties["ViewData"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ViewData", value));
			}
		}
	}

	[Remote]
	public ViewFieldCollection ViewFields
	{
		get
		{
			ViewFieldCollection viewFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ViewFields", out var value))
			{
				viewFieldCollection = (ViewFieldCollection)value;
			}
			else
			{
				viewFieldCollection = new ViewFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ViewFields"));
				base.ObjectData.ClientObjectProperties["ViewFields"] = viewFieldCollection;
			}
			return viewFieldCollection;
		}
	}

	internal void InitFromCreationInformation(ViewCreationInformation creation)
	{
		if (creation != null)
		{
			base.ObjectData.Properties["Title"] = creation.Title;
			base.ObjectData.Properties["Paged"] = creation.Paged;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public View(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "Aggregations":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Aggregations"] = reader.ReadString();
			break;
		case "AggregationsStatus":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AggregationsStatus"] = reader.ReadString();
			break;
		case "BaseViewId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BaseViewId"] = reader.ReadString();
			break;
		case "ContentTypeId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContentTypeId"] = reader.Read<ContentTypeId>();
			break;
		case "DefaultView":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultView"] = reader.ReadBoolean();
			break;
		case "DefaultViewForContentType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultViewForContentType"] = reader.ReadBoolean();
			break;
		case "EditorModified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EditorModified"] = reader.ReadBoolean();
			break;
		case "Formats":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Formats"] = reader.ReadString();
			break;
		case "Hidden":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Hidden"] = reader.ReadBoolean();
			break;
		case "HtmlSchemaXml":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HtmlSchemaXml"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "ImageUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ImageUrl"] = reader.ReadString();
			break;
		case "IncludeRootFolder":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IncludeRootFolder"] = reader.ReadBoolean();
			break;
		case "ViewJoins":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ViewJoins"] = reader.ReadString();
			break;
		case "JSLink":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["JSLink"] = reader.ReadString();
			break;
		case "ListViewXml":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ListViewXml"] = reader.ReadString();
			break;
		case "Method":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Method"] = reader.ReadString();
			break;
		case "MobileDefaultView":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MobileDefaultView"] = reader.ReadBoolean();
			break;
		case "MobileView":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MobileView"] = reader.ReadBoolean();
			break;
		case "ModerationType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ModerationType"] = reader.ReadString();
			break;
		case "OrderedView":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OrderedView"] = reader.ReadBoolean();
			break;
		case "Paged":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Paged"] = reader.ReadBoolean();
			break;
		case "PersonalView":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PersonalView"] = reader.ReadBoolean();
			break;
		case "ViewProjectedFields":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ViewProjectedFields"] = reader.ReadString();
			break;
		case "ViewQuery":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ViewQuery"] = reader.ReadString();
			break;
		case "ReadOnlyView":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ReadOnlyView"] = reader.ReadBoolean();
			break;
		case "RequiresClientIntegration":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RequiresClientIntegration"] = reader.ReadBoolean();
			break;
		case "RowLimit":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RowLimit"] = reader.ReadUInt32();
			break;
		case "Scope":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Scope"] = reader.ReadEnum<ViewScope>();
			break;
		case "ServerRelativeUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeUrl"] = reader.ReadString();
			break;
		case "StyleId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StyleId"] = reader.ReadString();
			break;
		case "Threaded":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Threaded"] = reader.ReadBoolean();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		case "Toolbar":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Toolbar"] = reader.ReadString();
			break;
		case "ToolbarTemplateName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ToolbarTemplateName"] = reader.ReadString();
			break;
		case "ViewType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ViewType"] = reader.ReadString();
			break;
		case "ViewData":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ViewData"] = reader.ReadString();
			break;
		case "ViewFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ViewFields", ViewFields, reader);
			ViewFields.FromJson(reader);
			break;
		}
		return flag;
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}

	[Remote]
	public ClientResult<string> RenderAsHtml()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "RenderAsHtml", null);
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}
}
