using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.CustomizableString", ServerTypeId = "{13ebb0d0-559a-4248-ba69-c57d5fabf4c4}")]
public sealed class CustomizableString : ClientObject
{
	[Remote]
	public string DefaultValue
	{
		get
		{
			CheckUninitializedProperty("DefaultValue");
			return (string)base.ObjectData.Properties["DefaultValue"];
		}
	}

	[Remote]
	public bool UsesDefaultValue
	{
		get
		{
			CheckUninitializedProperty("UsesDefaultValue");
			return (bool)base.ObjectData.Properties["UsesDefaultValue"];
		}
		set
		{
			base.ObjectData.Properties["UsesDefaultValue"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "UsesDefaultValue", value));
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
	public CustomizableString(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DefaultValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultValue"] = reader.ReadString();
			break;
		case "UsesDefaultValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["UsesDefaultValue"] = reader.ReadBoolean();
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
