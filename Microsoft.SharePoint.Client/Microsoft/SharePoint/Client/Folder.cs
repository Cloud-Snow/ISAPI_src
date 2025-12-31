using System;
using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.Folder", ServerTypeId = "{dbe8175a-505d-4eff-bec4-6c809709808b}")]
public class Folder : ClientObject
{
	[Remote]
	public IList<ContentTypeId> ContentTypeOrder
	{
		get
		{
			CheckUninitializedProperty("ContentTypeOrder");
			return (IList<ContentTypeId>)base.ObjectData.Properties["ContentTypeOrder"];
		}
	}

	[Remote]
	public bool Exists
	{
		get
		{
			CheckUninitializedProperty("Exists");
			return (bool)base.ObjectData.Properties["Exists"];
		}
	}

	[Remote]
	public FileCollection Files
	{
		get
		{
			FileCollection fileCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Files", out var value))
			{
				fileCollection = (FileCollection)value;
			}
			else
			{
				fileCollection = new FileCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Files"));
				base.ObjectData.ClientObjectProperties["Files"] = fileCollection;
			}
			return fileCollection;
		}
	}

	[Remote]
	public bool IsWOPIEnabled
	{
		get
		{
			CheckUninitializedProperty("IsWOPIEnabled");
			return (bool)base.ObjectData.Properties["IsWOPIEnabled"];
		}
	}

	[Remote]
	public ListItem ListItemAllFields
	{
		get
		{
			ListItem listItem;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ListItemAllFields", out var value))
			{
				listItem = (ListItem)value;
			}
			else
			{
				listItem = new ListItem(base.Context, new ObjectPathProperty(base.Context, base.Path, "ListItemAllFields"));
				base.ObjectData.ClientObjectProperties["ListItemAllFields"] = listItem;
			}
			return listItem;
		}
	}

	[Remote]
	public int ItemCount
	{
		get
		{
			CheckUninitializedProperty("ItemCount");
			return (int)base.ObjectData.Properties["ItemCount"];
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
	}

	[Remote]
	public Folder ParentFolder
	{
		get
		{
			Folder folder;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ParentFolder", out var value))
			{
				folder = (Folder)value;
			}
			else
			{
				folder = new Folder(base.Context, new ObjectPathProperty(base.Context, base.Path, "ParentFolder"));
				base.ObjectData.ClientObjectProperties["ParentFolder"] = folder;
			}
			return folder;
		}
	}

	[Remote]
	public string ProgID
	{
		get
		{
			CheckUninitializedProperty("ProgID");
			return (string)base.ObjectData.Properties["ProgID"];
		}
	}

	[Remote]
	public PropertyValues Properties
	{
		get
		{
			PropertyValues propertyValues;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Properties", out var value))
			{
				propertyValues = (PropertyValues)value;
			}
			else
			{
				propertyValues = new PropertyValues(base.Context, new ObjectPathProperty(base.Context, base.Path, "Properties"));
				base.ObjectData.ClientObjectProperties["Properties"] = propertyValues;
			}
			return propertyValues;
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
	public StorageMetrics StorageMetrics
	{
		get
		{
			StorageMetrics storageMetrics;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("StorageMetrics", out var value))
			{
				storageMetrics = (StorageMetrics)value;
			}
			else
			{
				storageMetrics = new StorageMetrics(base.Context, new ObjectPathProperty(base.Context, base.Path, "StorageMetrics"));
				base.ObjectData.ClientObjectProperties["StorageMetrics"] = storageMetrics;
			}
			return storageMetrics;
		}
	}

	[Remote]
	public FolderCollection Folders
	{
		get
		{
			FolderCollection folderCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Folders", out var value))
			{
				folderCollection = (FolderCollection)value;
			}
			else
			{
				folderCollection = new FolderCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Folders"));
				base.ObjectData.ClientObjectProperties["Folders"] = folderCollection;
			}
			return folderCollection;
		}
	}

	[Remote]
	public DateTime TimeCreated
	{
		get
		{
			CheckUninitializedProperty("TimeCreated");
			return (DateTime)base.ObjectData.Properties["TimeCreated"];
		}
	}

	[Remote]
	public DateTime TimeLastModified
	{
		get
		{
			CheckUninitializedProperty("TimeLastModified");
			return (DateTime)base.ObjectData.Properties["TimeLastModified"];
		}
	}

	[Remote]
	public IList<ContentTypeId> UniqueContentTypeOrder
	{
		get
		{
			CheckUninitializedProperty("UniqueContentTypeOrder");
			return (IList<ContentTypeId>)base.ObjectData.Properties["UniqueContentTypeOrder"];
		}
		set
		{
			base.ObjectData.Properties["UniqueContentTypeOrder"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UniqueContentTypeOrder", value));
			}
		}
	}

	[Remote]
	public Guid UniqueId
	{
		get
		{
			CheckUninitializedProperty("UniqueId");
			return (Guid)base.ObjectData.Properties["UniqueId"];
		}
	}

	[Remote]
	public string WelcomePage
	{
		get
		{
			CheckUninitializedProperty("WelcomePage");
			return (string)base.ObjectData.Properties["WelcomePage"];
		}
		set
		{
			if (base.Context.ValidateOnClient && value == null)
			{
				throw ClientUtility.CreateArgumentNullException("value");
			}
			base.ObjectData.Properties["WelcomePage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "WelcomePage", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Folder(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ContentTypeOrder":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContentTypeOrder"] = reader.ReadList<ContentTypeId>();
			break;
		case "Exists":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Exists"] = reader.ReadBoolean();
			break;
		case "Files":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Files", Files, reader);
			Files.FromJson(reader);
			break;
		case "IsWOPIEnabled":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsWOPIEnabled"] = reader.ReadBoolean();
			break;
		case "ListItemAllFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ListItemAllFields", ListItemAllFields, reader);
			ListItemAllFields.FromJson(reader);
			break;
		case "ItemCount":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ItemCount"] = reader.ReadInt32();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "ParentFolder":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ParentFolder", ParentFolder, reader);
			ParentFolder.FromJson(reader);
			break;
		case "ProgID":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProgID"] = reader.ReadString();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Properties", Properties, reader);
			Properties.FromJson(reader);
			break;
		case "ServerRelativeUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ServerRelativeUrl"] = reader.ReadString();
			break;
		case "StorageMetrics":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("StorageMetrics", StorageMetrics, reader);
			StorageMetrics.FromJson(reader);
			break;
		case "Folders":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Folders", Folders, reader);
			Folders.FromJson(reader);
			break;
		case "TimeCreated":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TimeCreated"] = reader.ReadDateTime();
			break;
		case "TimeLastModified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TimeLastModified"] = reader.ReadDateTime();
			break;
		case "UniqueContentTypeOrder":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UniqueContentTypeOrder"] = reader.ReadList<ContentTypeId>();
			break;
		case "UniqueId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UniqueId"] = reader.ReadGuid();
			break;
		case "WelcomePage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["WelcomePage"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[Remote]
	public ChangeCollection GetListItemChanges(ChangeQuery query)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && query == null)
		{
			throw ClientUtility.CreateArgumentNullException("query");
		}
		return new ChangeCollection(context, new ObjectPathMethod(context, base.Path, "GetListItemChanges", new object[1] { query }));
	}

	[Remote]
	public void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
	}

	[Remote]
	public void MoveTo(string newUrl)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "MoveTo", new object[1] { newUrl });
		context.AddQuery(query);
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
	public ClientResult<Guid> Recycle()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "Recycle", null);
		context.AddQuery(clientAction);
		ClientResult<Guid> clientResult = new ClientResult<Guid>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		RemoveFromParentCollection();
		return clientResult;
	}
}
