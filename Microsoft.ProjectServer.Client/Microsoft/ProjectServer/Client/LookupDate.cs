using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.LookupDate", ServerTypeId = "{000a23b2-3bc1-4ca4-8dd6-165bbd9b256c}")]
public class LookupDate : LookupEntry
{
	[Remote]
	public DateTime Value
	{
		get
		{
			CheckUninitializedProperty("Value");
			return (DateTime)base.ObjectData.Properties["Value"];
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
	public LookupDate(ClientRuntimeContext context, ObjectPath objectPath)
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
			base.ObjectData.Properties["Value"] = reader.ReadDateTime();
		}
		return flag;
	}
}
