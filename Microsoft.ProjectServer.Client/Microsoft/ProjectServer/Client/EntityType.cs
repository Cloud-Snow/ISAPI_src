using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.EntityType", ServerTypeId = "{91585f46-a1c2-40c2-b5b4-7c29a3fb40ff}")]
public class EntityType : ClientObject
{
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
	public Guid ID
	{
		get
		{
			CheckUninitializedProperty("ID");
			return (Guid)base.ObjectData.Properties["ID"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public EntityType(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "ID":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ID"] = reader.ReadGuid();
			break;
		}
		return flag;
	}
}
