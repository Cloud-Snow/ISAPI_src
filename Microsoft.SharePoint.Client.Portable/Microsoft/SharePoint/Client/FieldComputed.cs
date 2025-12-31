using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldComputed", ServerTypeId = "{379b8994-f0e7-4c74-a1e6-185eb8600c3c}")]
public class FieldComputed : Field
{
	[Remote]
	public bool EnableLookup
	{
		get
		{
			CheckUninitializedProperty("EnableLookup");
			return (bool)base.ObjectData.Properties["EnableLookup"];
		}
		set
		{
			base.ObjectData.Properties["EnableLookup"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableLookup", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldComputed(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "EnableLookup")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableLookup"] = reader.ReadBoolean();
		}
		return flag;
	}
}
