using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.BusinessData.MetadataModel;

[ScriptType("SP.BusinessData.EntityField", ServerTypeId = "{2ea29bd5-5a5e-407c-a956-ba7babc6dcc7}")]
public sealed class EntityField : ClientObject
{
	[Remote]
	public bool ContainsLocalizedDisplayName
	{
		get
		{
			CheckUninitializedProperty("ContainsLocalizedDisplayName");
			return (bool)base.ObjectData.Properties["ContainsLocalizedDisplayName"];
		}
	}

	[Remote]
	public string DefaultDisplayName
	{
		get
		{
			CheckUninitializedProperty("DefaultDisplayName");
			return (string)base.ObjectData.Properties["DefaultDisplayName"];
		}
	}

	[Remote]
	public string LocalizedDisplayName
	{
		get
		{
			CheckUninitializedProperty("LocalizedDisplayName");
			return (string)base.ObjectData.Properties["LocalizedDisplayName"];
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

	[EditorBrowsable(EditorBrowsableState.Never)]
	public EntityField(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ContainsLocalizedDisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ContainsLocalizedDisplayName"] = reader.ReadBoolean();
			break;
		case "DefaultDisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultDisplayName"] = reader.ReadString();
			break;
		case "LocalizedDisplayName":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LocalizedDisplayName"] = reader.ReadString();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
