using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldMultiChoice", ServerTypeId = "{284c160f-3783-4344-a471-80e032719f26}")]
public class FieldMultiChoice : Field
{
	[Remote]
	public bool FillInChoice
	{
		get
		{
			CheckUninitializedProperty("FillInChoice");
			return (bool)base.ObjectData.Properties["FillInChoice"];
		}
		set
		{
			base.ObjectData.Properties["FillInChoice"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FillInChoice", value));
			}
		}
	}

	[Remote]
	public string Mappings
	{
		get
		{
			CheckUninitializedProperty("Mappings");
			return (string)base.ObjectData.Properties["Mappings"];
		}
	}

	[Remote]
	public string[] Choices
	{
		get
		{
			CheckUninitializedProperty("Choices");
			return (string[])base.ObjectData.Properties["Choices"];
		}
		set
		{
			base.ObjectData.Properties["Choices"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Choices", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldMultiChoice(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FillInChoice":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FillInChoice"] = reader.ReadBoolean();
			break;
		case "Mappings":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Mappings"] = reader.ReadString();
			break;
		case "Choices":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Choices"] = reader.ReadStringArray();
			break;
		}
		return flag;
	}
}
