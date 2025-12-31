using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldNumber", ServerTypeId = "{e32d2a19-d2a8-428c-b056-ea71ede547ce}")]
public class FieldNumber : Field
{
	[Remote]
	public double MaximumValue
	{
		get
		{
			CheckUninitializedProperty("MaximumValue");
			return (double)base.ObjectData.Properties["MaximumValue"];
		}
		set
		{
			base.ObjectData.Properties["MaximumValue"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MaximumValue", value));
			}
		}
	}

	[Remote]
	public double MinimumValue
	{
		get
		{
			CheckUninitializedProperty("MinimumValue");
			return (double)base.ObjectData.Properties["MinimumValue"];
		}
		set
		{
			base.ObjectData.Properties["MinimumValue"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MinimumValue", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldNumber(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "MaximumValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MaximumValue"] = reader.ReadDouble();
			break;
		case "MinimumValue":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MinimumValue"] = reader.ReadDouble();
			break;
		}
		return flag;
	}
}
