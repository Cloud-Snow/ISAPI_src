using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.LocationDisplaySetting", ServerTypeId = "{c9d8b21d-774a-4940-a45d-dc74859c0e6f}")]
public sealed class LocationDisplaySetting : ClientObject
{
	[Remote]
	public string Color
	{
		get
		{
			CheckUninitializedProperty("Color");
			return (string)base.ObjectData.Properties["Color"];
		}
		set
		{
			base.ObjectData.Properties["Color"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Color", value));
			}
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
		set
		{
			base.ObjectData.Properties["Id"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Id", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LocationDisplaySetting(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Color":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Color"] = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
