using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.LookupDuration", ServerTypeId = "{33a4abd4-cea1-4c09-9347-3760045f124d}")]
public class LookupDuration : LookupEntry
{
	[Remote]
	public string Value
	{
		get
		{
			CheckUninitializedProperty("Value");
			return (string)base.ObjectData.Properties["Value"];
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

	[Remote]
	public TimeSpan ValueTimeSpan
	{
		get
		{
			CheckUninitializedProperty("ValueTimeSpan");
			return (TimeSpan)base.ObjectData.Properties["ValueTimeSpan"];
		}
		set
		{
			base.ObjectData.Properties["ValueTimeSpan"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ValueTimeSpan", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LookupDuration(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Value":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Value"] = reader.ReadString();
			break;
		case "ValueTimeSpan":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ValueTimeSpan"] = reader.ReadTimeSpan();
			break;
		}
		return flag;
	}
}
