using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.DashboardScriptExtensionInfo", ServerTypeId = "{d262cc71-32db-4f83-8a1c-6986bd6f733f}")]
public sealed class DashboardScriptExtensionInfo : ClientObject
{
	[Remote]
	public string ProviderKey
	{
		get
		{
			CheckUninitializedProperty("ProviderKey");
			return (string)base.ObjectData.Properties["ProviderKey"];
		}
		set
		{
			base.ObjectData.Properties["ProviderKey"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProviderKey", value));
			}
		}
	}

	[Remote]
	public string ScriptClass
	{
		get
		{
			CheckUninitializedProperty("ScriptClass");
			return (string)base.ObjectData.Properties["ScriptClass"];
		}
		set
		{
			base.ObjectData.Properties["ScriptClass"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ScriptClass", value));
			}
		}
	}

	[Remote]
	public string ScriptData
	{
		get
		{
			CheckUninitializedProperty("ScriptData");
			return (string)base.ObjectData.Properties["ScriptData"];
		}
		set
		{
			base.ObjectData.Properties["ScriptData"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ScriptData", value));
			}
		}
	}

	[Remote]
	public string[] ScriptFiles
	{
		get
		{
			CheckUninitializedProperty("ScriptFiles");
			return (string[])base.ObjectData.Properties["ScriptFiles"];
		}
		set
		{
			base.ObjectData.Properties["ScriptFiles"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ScriptFiles", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DashboardScriptExtensionInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "ProviderKey":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ProviderKey"] = reader.ReadString();
			break;
		case "ScriptClass":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScriptClass"] = reader.ReadString();
			break;
		case "ScriptData":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScriptData"] = reader.ReadString();
			break;
		case "ScriptFiles":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScriptFiles"] = reader.ReadStringArray();
			break;
		}
		return flag;
	}
}
