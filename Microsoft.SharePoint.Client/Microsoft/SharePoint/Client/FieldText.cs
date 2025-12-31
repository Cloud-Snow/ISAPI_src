using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldText", ServerTypeId = "{47cba3a7-3327-4fa1-ac10-73a7a182fe05}")]
public class FieldText : Field
{
	[Remote]
	public int MaxLength
	{
		get
		{
			CheckUninitializedProperty("MaxLength");
			return (int)base.ObjectData.Properties["MaxLength"];
		}
		set
		{
			if (base.Context.ValidateOnClient)
			{
				if (value < 1)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
				if (value > 255)
				{
					throw ClientUtility.CreateArgumentException("value");
				}
			}
			base.ObjectData.Properties["MaxLength"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MaxLength", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldText(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "MaxLength")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MaxLength"] = reader.ReadInt32();
		}
		return flag;
	}
}
