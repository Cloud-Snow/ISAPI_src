using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldUrl", ServerTypeId = "{b1ae9217-e0b0-4e34-9604-bd2462647ee9}")]
public class FieldUrl : Field
{
	[Remote]
	public UrlFieldFormatType DisplayFormat
	{
		get
		{
			CheckUninitializedProperty("DisplayFormat");
			return (UrlFieldFormatType)base.ObjectData.Properties["DisplayFormat"];
		}
		set
		{
			base.ObjectData.Properties["DisplayFormat"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DisplayFormat", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldUrl(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "DisplayFormat")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DisplayFormat"] = reader.ReadEnum<UrlFieldFormatType>();
		}
		return flag;
	}
}
