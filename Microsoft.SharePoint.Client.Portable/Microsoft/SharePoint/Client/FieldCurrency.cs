using System.ComponentModel;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.FieldCurrency", ServerTypeId = "{e03ca5f6-5f18-47f3-8ab4-74caba56ee1e}")]
public class FieldCurrency : FieldNumber
{
	[Remote]
	public int CurrencyLocaleId
	{
		get
		{
			CheckUninitializedProperty("CurrencyLocaleId");
			return (int)base.ObjectData.Properties["CurrencyLocaleId"];
		}
		set
		{
			base.ObjectData.Properties["CurrencyLocaleId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CurrencyLocaleId", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public FieldCurrency(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "CurrencyLocaleId")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CurrencyLocaleId"] = reader.ReadInt32();
		}
		return flag;
	}
}
