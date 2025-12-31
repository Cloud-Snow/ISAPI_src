using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.LookupCost", ServerTypeId = "{e62beb6e-3042-4ca0-abed-6b01caafe08f}")]
public class LookupCost : LookupEntry
{
	[Remote]
	public decimal Value
	{
		get
		{
			CheckUninitializedProperty("Value");
			return (decimal)base.ObjectData.Properties["Value"];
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
	public LookupCost(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "Value")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Value"] = reader.ReadDecimal();
		}
		return flag;
	}
}
