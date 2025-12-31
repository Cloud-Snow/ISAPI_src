using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.SharingPermissionInformation", ServerTypeId = "{1a97a9b7-5f9f-4da3-9402-48324bcb9d9f}")]
public class SharingPermissionInformation : ClientObject
{
	[Remote]
	public bool IsDefaultPermission
	{
		get
		{
			CheckUninitializedProperty("IsDefaultPermission");
			return (bool)base.ObjectData.Properties["IsDefaultPermission"];
		}
	}

	[Remote]
	public string PermissionDescription
	{
		get
		{
			CheckUninitializedProperty("PermissionDescription");
			return (string)base.ObjectData.Properties["PermissionDescription"];
		}
	}

	[Remote]
	public string PermissionId
	{
		get
		{
			CheckUninitializedProperty("PermissionId");
			return (string)base.ObjectData.Properties["PermissionId"];
		}
	}

	[Remote]
	public SharingPermissionKind PermissionKind
	{
		get
		{
			CheckUninitializedProperty("PermissionKind");
			return (SharingPermissionKind)base.ObjectData.Properties["PermissionKind"];
		}
	}

	[Remote]
	public string PermissionName
	{
		get
		{
			CheckUninitializedProperty("PermissionName");
			return (string)base.ObjectData.Properties["PermissionName"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public SharingPermissionInformation(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "IsDefaultPermission":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsDefaultPermission"] = reader.ReadBoolean();
			break;
		case "PermissionDescription":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PermissionDescription"] = reader.ReadString();
			break;
		case "PermissionId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PermissionId"] = reader.ReadString();
			break;
		case "PermissionKind":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PermissionKind"] = reader.ReadEnum<SharingPermissionKind>();
			break;
		case "PermissionName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PermissionName"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
