using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.LookupText", ServerTypeId = "{de66d57e-c57b-495c-9ddf-fd383b41d818}")]
public class LookupText : LookupEntry
{
	[Remote]
	public bool HasChildren
	{
		get
		{
			CheckUninitializedProperty("HasChildren");
			return (bool)base.ObjectData.Properties["HasChildren"];
		}
	}

	[Remote]
	public LookupMask Mask
	{
		get
		{
			CheckUninitializedProperty("Mask");
			return (LookupMask)base.ObjectData.Properties["Mask"];
		}
	}

	[Remote]
	public LookupText Parent
	{
		get
		{
			LookupText lookupText;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Parent", out var value))
			{
				lookupText = (LookupText)value;
			}
			else
			{
				lookupText = new LookupText(base.Context, new ObjectPathProperty(base.Context, base.Path, "Parent"));
				base.ObjectData.ClientObjectProperties["Parent"] = lookupText;
			}
			return lookupText;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["Parent"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Parent", value));
			}
		}
	}

	[Remote]
	public string Value
	{
		get
		{
			CheckUninitializedProperty("Value");
			return (string)base.ObjectData.Properties["Value"];
		}
		set
		{
			base.ObjectData.Properties["Value"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Value", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LookupText(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "HasChildren":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasChildren"] = reader.ReadBoolean();
			break;
		case "Mask":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Mask"] = reader.Read<LookupMask>();
			break;
		case "Parent":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Parent", Parent, reader);
			Parent.FromJson(reader);
			break;
		case "Value":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Value"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
