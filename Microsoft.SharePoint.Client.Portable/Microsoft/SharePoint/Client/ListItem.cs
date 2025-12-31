using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client.Utilities;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ListItem", ServerTypeId = "{53cc48c0-1777-47b7-99ca-729390f06602}")]
public class ListItem : SecurableObject
{
	public Dictionary<string, object> FieldValues
	{
		get
		{
			Dictionary<string, object> dictionary = null;
			object value = null;
			if (base.ObjectData.MethodReturnObjects.TryGetValue("$m_dict", out value))
			{
				dictionary = value as Dictionary<string, object>;
			}
			if (dictionary == null)
			{
				dictionary = new Dictionary<string, object>();
				base.ObjectData.MethodReturnObjects["$m_dict"] = dictionary;
			}
			return dictionary;
		}
	}

	public object this[string fieldName]
	{
		[PseudoRemote(Name = "GetFieldValue")]
		get
		{
			return GetFieldValue(fieldName);
		}
		[Remote(Name = "SetFieldValue")]
		set
		{
			SetFieldValue(fieldName, value);
		}
	}

	[Remote]
	public AttachmentCollection AttachmentFiles
	{
		get
		{
			AttachmentCollection attachmentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AttachmentFiles", out var value))
			{
				attachmentCollection = (AttachmentCollection)value;
			}
			else
			{
				attachmentCollection = new AttachmentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "AttachmentFiles"));
				base.ObjectData.ClientObjectProperties["AttachmentFiles"] = attachmentCollection;
			}
			return attachmentCollection;
		}
	}

	[Remote]
	public ContentType ContentType
	{
		get
		{
			ContentType contentType;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ContentType", out var value))
			{
				contentType = (ContentType)value;
			}
			else
			{
				contentType = new ContentType(base.Context, new ObjectPathProperty(base.Context, base.Path, "ContentType"));
				base.ObjectData.ClientObjectProperties["ContentType"] = contentType;
			}
			return contentType;
		}
	}

	[Remote]
	public string DisplayName
	{
		get
		{
			CheckUninitializedProperty("DisplayName");
			return (string)base.ObjectData.Properties["DisplayName"];
		}
	}

	[Remote]
	public DlpPolicyTip GetDlpPolicyTip
	{
		get
		{
			DlpPolicyTip dlpPolicyTip;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("GetDlpPolicyTip", out var value))
			{
				dlpPolicyTip = (DlpPolicyTip)value;
			}
			else
			{
				dlpPolicyTip = new DlpPolicyTip(base.Context, new ObjectPathProperty(base.Context, base.Path, "GetDlpPolicyTip"));
				base.ObjectData.ClientObjectProperties["GetDlpPolicyTip"] = dlpPolicyTip;
			}
			return dlpPolicyTip;
		}
	}

	[Remote]
	public BasePermissions EffectiveBasePermissions
	{
		get
		{
			CheckUninitializedProperty("EffectiveBasePermissions");
			return (BasePermissions)base.ObjectData.Properties["EffectiveBasePermissions"];
		}
	}

	[Remote]
	public BasePermissions EffectiveBasePermissionsForUI
	{
		get
		{
			CheckUninitializedProperty("EffectiveBasePermissionsForUI");
			return (BasePermissions)base.ObjectData.Properties["EffectiveBasePermissionsForUI"];
		}
	}

	[Remote]
	public FieldStringValues FieldValuesAsHtml
	{
		get
		{
			FieldStringValues fieldStringValues;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("FieldValuesAsHtml", out var value))
			{
				fieldStringValues = (FieldStringValues)value;
			}
			else
			{
				fieldStringValues = new FieldStringValues(base.Context, new ObjectPathProperty(base.Context, base.Path, "FieldValuesAsHtml"));
				base.ObjectData.ClientObjectProperties["FieldValuesAsHtml"] = fieldStringValues;
			}
			return fieldStringValues;
		}
	}

	[Remote]
	public FieldStringValues FieldValuesAsText
	{
		get
		{
			FieldStringValues fieldStringValues;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("FieldValuesAsText", out var value))
			{
				fieldStringValues = (FieldStringValues)value;
			}
			else
			{
				fieldStringValues = new FieldStringValues(base.Context, new ObjectPathProperty(base.Context, base.Path, "FieldValuesAsText"));
				base.ObjectData.ClientObjectProperties["FieldValuesAsText"] = fieldStringValues;
			}
			return fieldStringValues;
		}
	}

	[Remote]
	public FieldStringValues FieldValuesForEdit
	{
		get
		{
			FieldStringValues fieldStringValues;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("FieldValuesForEdit", out var value))
			{
				fieldStringValues = (FieldStringValues)value;
			}
			else
			{
				fieldStringValues = new FieldStringValues(base.Context, new ObjectPathProperty(base.Context, base.Path, "FieldValuesForEdit"));
				base.ObjectData.ClientObjectProperties["FieldValuesForEdit"] = fieldStringValues;
			}
			return fieldStringValues;
		}
	}

	[Remote]
	public File File
	{
		get
		{
			File file;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("File", out var value))
			{
				file = (File)value;
			}
			else
			{
				file = new File(base.Context, new ObjectPathProperty(base.Context, base.Path, "File"));
				base.ObjectData.ClientObjectProperties["File"] = file;
			}
			return file;
		}
	}

	[Remote]
	public FileSystemObjectType FileSystemObjectType
	{
		get
		{
			CheckUninitializedProperty("FileSystemObjectType");
			return (FileSystemObjectType)base.ObjectData.Properties["FileSystemObjectType"];
		}
	}

	[Remote]
	public Folder Folder
	{
		get
		{
			Folder folder;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Folder", out var value))
			{
				folder = (Folder)value;
			}
			else
			{
				folder = new Folder(base.Context, new ObjectPathProperty(base.Context, base.Path, "Folder"));
				base.ObjectData.ClientObjectProperties["Folder"] = folder;
			}
			return folder;
		}
	}

	[Remote]
	public int Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (int)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public List ParentList
	{
		get
		{
			List list;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ParentList", out var value))
			{
				list = (List)value;
			}
			else
			{
				list = new List(base.Context, new ObjectPathProperty(base.Context, base.Path, "ParentList"));
				base.ObjectData.ClientObjectProperties["ParentList"] = list;
			}
			return list;
		}
	}

	[Remote]
	public string Client_Title
	{
		get
		{
			CheckUninitializedProperty("Client_Title");
			return (string)base.ObjectData.Properties["Client_Title"];
		}
	}

	internal void InitFromCreationInformation(ListItemCreationInformation creation)
	{
		if (creation != null)
		{
			base.ObjectData.Properties["FileSystemObjectType"] = creation.UnderlyingObjectType;
			base.ObjectData.Properties["Id"] = -1;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ListItem(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override void InitNonPropertyFieldFromJson(string peekedName, JsonReader reader)
	{
		KeyValuePair<string, object> keyValuePair = reader.ReadKeyValue();
		FieldValues[keyValuePair.Key] = keyValuePair.Value;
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
		case "AttachmentFiles":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AttachmentFiles", AttachmentFiles, reader);
			AttachmentFiles.FromJson(reader);
			break;
		case "ContentType":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ContentType", ContentType, reader);
			ContentType.FromJson(reader);
			break;
		case "DisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayName"] = reader.ReadString();
			break;
		case "GetDlpPolicyTip":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("GetDlpPolicyTip", GetDlpPolicyTip, reader);
			GetDlpPolicyTip.FromJson(reader);
			break;
		case "EffectiveBasePermissions":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EffectiveBasePermissions"] = reader.Read<BasePermissions>();
			break;
		case "EffectiveBasePermissionsForUI":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EffectiveBasePermissionsForUI"] = reader.Read<BasePermissions>();
			break;
		case "FieldValuesAsHtml":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("FieldValuesAsHtml", FieldValuesAsHtml, reader);
			FieldValuesAsHtml.FromJson(reader);
			break;
		case "FieldValuesAsText":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("FieldValuesAsText", FieldValuesAsText, reader);
			FieldValuesAsText.FromJson(reader);
			break;
		case "FieldValuesForEdit":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("FieldValuesForEdit", FieldValuesForEdit, reader);
			FieldValuesForEdit.FromJson(reader);
			break;
		case "File":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("File", File, reader);
			File.FromJson(reader);
			break;
		case "FileSystemObjectType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FileSystemObjectType"] = reader.ReadEnum<FileSystemObjectType>();
			break;
		case "Folder":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Folder", Folder, reader);
			Folder.FromJson(reader);
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "ParentList":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ParentList", ParentList, reader);
			ParentList.FromJson(reader);
			break;
		case "Client_Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Client_Title"] = reader.ReadString();
			break;
		}
		return flag;
	}

	[PseudoRemote]
	internal object GetFieldValue(string fieldName)
	{
		object value = null;
		if (FieldValues.TryGetValue(fieldName, out value))
		{
			return value;
		}
		throw new PropertyOrFieldNotInitializedException();
	}

	public override void RefreshLoad()
	{
		base.RefreshLoad();
		LoadExpandoFields();
	}

	protected override void LoadExpandoFields()
	{
		foreach (string key in FieldValues.Keys)
		{
			Retrieve(key);
		}
	}

	[Remote]
	public virtual void DeleteObject()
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

	[Remote]
	public ClientResult<BasePermissions> GetUserEffectivePermissions(string userName)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && userName == null)
		{
			throw ClientUtility.CreateArgumentNullException("userName");
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetUserEffectivePermissions", new object[1] { userName });
		context.AddQuery(clientAction);
		ClientResult<BasePermissions> clientResult = new ClientResult<BasePermissions>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<PolicyTipUserActionResult> OverridePolicyTip(PolicyTipUserAction userAction, string justification)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "OverridePolicyTip", new object[2] { userAction, justification });
		context.AddQuery(clientAction);
		ClientResult<PolicyTipUserActionResult> clientResult = new ClientResult<PolicyTipUserActionResult>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public ClientResult<string> GetWOPIFrameUrl(SPWOPIFrameAction action)
	{
		ClientRuntimeContext context = base.Context;
		ClientAction clientAction = new ClientActionInvokeMethod(this, "GetWOPIFrameUrl", new object[1] { action });
		context.AddQuery(clientAction);
		ClientResult<string> clientResult = new ClientResult<string>();
		context.AddQueryIdAndResultObject(clientAction.Id, clientResult);
		return clientResult;
	}

	[Remote]
	public virtual void Update()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "Update", null);
		context.AddQuery(query);
		RefreshLoad();
	}

	[Remote]
	public ChangeCollection GetChanges(ChangeQuery query)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && query == null)
		{
			throw ClientUtility.CreateArgumentNullException("query");
		}
		return new ChangeCollection(context, new ObjectPathMethod(context, base.Path, "GetChanges", new object[1] { query }));
	}

	[Remote]
	internal void SetFieldValue(string fieldName, object value)
	{
		ClientRuntimeContext context = base.Context;
		FieldValues[fieldName] = value;
		ClientAction query = new ClientActionInvokeMethod(this, "SetFieldValue", new object[2] { fieldName, value });
		context?.AddQuery(query);
	}

	[Remote]
	public void ParseAndSetFieldValue(string fieldName, string value)
	{
		ClientRuntimeContext context = base.Context;
		FieldValues[fieldName] = value;
		ClientAction query = new ClientActionInvokeMethod(this, "ParseAndSetFieldValue", new object[2] { fieldName, value });
		context?.AddQuery(query);
	}

	[Remote]
	public IList<ListItemFormUpdateValue> ValidateUpdateListItem(IList<ListItemFormUpdateValue> formValues, bool bNewDocumentUpdate, string checkInComment)
	{
		ClientRuntimeContext context = base.Context;
		if (base.Context.ValidateOnClient && formValues == null)
		{
			throw ClientUtility.CreateArgumentNullException("formValues");
		}
		ClientAction clientAction = new ClientActionInvokeMethod(this, "ValidateUpdateListItem", new object[3] { formValues, bNewDocumentUpdate, checkInComment });
		context.AddQuery(clientAction);
		IList<ListItemFormUpdateValue> list = new List<ListItemFormUpdateValue>();
		context.AddQueryIdAndResultObject(clientAction.Id, new ClientListResultHandler<ListItemFormUpdateValue>(list));
		return list;
	}
}
