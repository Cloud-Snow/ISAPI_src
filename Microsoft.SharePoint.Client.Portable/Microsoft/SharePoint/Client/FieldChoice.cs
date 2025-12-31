using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldChoice", ServerTypeId = "{a0b73943-fabc-47d3-b2c8-ec41b1216b1d}")]
public class FieldChoice : FieldMultiChoice
{
	[Remote]
	public ChoiceFormatType EditFormat
	{
		get
		{
			CheckUninitializedProperty("EditFormat");
			return (ChoiceFormatType)base.ObjectData.Properties["EditFormat"];
		}
		set
		{
			base.ObjectData.Properties["EditFormat"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EditFormat", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldChoice(ClientRuntimeContext context, ObjectPath objectPath)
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
		string text;
		if ((text = peekedName) != null && text == "EditFormat")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EditFormat"] = reader.ReadEnum<ChoiceFormatType>();
		}
		return flag;
	}
}
