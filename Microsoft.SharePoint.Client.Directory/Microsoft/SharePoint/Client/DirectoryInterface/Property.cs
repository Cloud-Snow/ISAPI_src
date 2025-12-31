using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.Property", ServerTypeId = "{f98b9e83-3180-49d4-9995-7738dfe87cdc}")]
public class Property : ClientObject
{
	[Remote]
	public bool IsInitialized
	{
		get
		{
			CheckUninitializedProperty("IsInitialized");
			return (bool)base.ObjectData.Properties["IsInitialized"];
		}
	}

	[Remote]
	public bool IsModified
	{
		get
		{
			CheckUninitializedProperty("IsModified");
			return (bool)base.ObjectData.Properties["IsModified"];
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
	public Property(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "IsInitialized":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsInitialized"] = reader.ReadBoolean();
			break;
		case "IsModified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsModified"] = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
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
