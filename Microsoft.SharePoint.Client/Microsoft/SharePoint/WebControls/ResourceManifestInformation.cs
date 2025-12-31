using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WebControls;

[ScriptType("Microsoft.SharePoint.WebControls.ResourceManifestInformation", ServerTypeId = "{4faa3fed-379c-4f9f-b0c7-fe0451ddab7e}")]
public class ResourceManifestInformation : ClientObject
{
	[Remote]
	public string RequireJsScriptBlock
	{
		get
		{
			CheckUninitializedProperty("RequireJsScriptBlock");
			return (string)base.ObjectData.Properties["RequireJsScriptBlock"];
		}
	}

	[Remote]
	public IDictionary<string, string> ScenarioMapping
	{
		get
		{
			CheckUninitializedProperty("ScenarioMapping");
			return (IDictionary<string, string>)base.ObjectData.Properties["ScenarioMapping"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ResourceManifestInformation(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "RequireJsScriptBlock":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RequireJsScriptBlock"] = reader.ReadString();
			break;
		case "ScenarioMapping":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ScenarioMapping"] = reader.ReadDictionary<string>();
			break;
		}
		return flag;
	}
}
