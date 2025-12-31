using System;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedDataCollection", ServerTypeId = "{1de211e0-243f-4788-af36-ccf84adf8960}")]
public class MicrofeedDataCollection : ClientObjectCollection<MicrofeedData>
{
	[Remote]
	public DateTime LastItemDeletedDate
	{
		get
		{
			CheckUninitializedProperty("LastItemDeletedDate");
			return (DateTime)base.ObjectData.Properties["LastItemDeletedDate"];
		}
		set
		{
			base.ObjectData.Properties["LastItemDeletedDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LastItemDeletedDate", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public MicrofeedDataCollection(ClientRuntimeContext context, ObjectPath objectPath)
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
		if ((text = peekedName) != null && text == "LastItemDeletedDate")
		{
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastItemDeletedDate"] = reader.ReadDateTime();
		}
		return flag;
	}

	[Remote]
	public void DeleteAll()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteAll", null);
		context.AddQuery(query);
	}
}
