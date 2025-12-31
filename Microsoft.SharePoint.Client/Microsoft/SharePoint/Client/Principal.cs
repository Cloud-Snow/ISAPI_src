using System.ComponentModel;
using Microsoft.SharePoint.Client.Utilities;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.Principal", ServerTypeId = "{8a76e712-17a1-4a40-b2df-cca7c060d78f}")]
public class Principal : ClientObject
{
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
	public bool IsHiddenInUI
	{
		get
		{
			CheckUninitializedProperty("IsHiddenInUI");
			return (bool)base.ObjectData.Properties["IsHiddenInUI"];
		}
	}

	[Remote]
	public string LoginName
	{
		get
		{
			CheckUninitializedProperty("LoginName");
			return (string)base.ObjectData.Properties["LoginName"];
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
	public PrincipalType PrincipalType
	{
		get
		{
			CheckUninitializedProperty("PrincipalType");
			return (PrincipalType)base.ObjectData.Properties["PrincipalType"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public Principal(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "IsHiddenInUI":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsHiddenInUI"] = reader.ReadBoolean();
			break;
		case "LoginName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LoginName"] = reader.ReadString();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		case "PrincipalType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PrincipalType"] = reader.ReadEnum<PrincipalType>();
			break;
		}
		return flag;
	}
}
