using System.Collections.Generic;
using System.ComponentModel;

namespace Microsoft.SharePoint.Client.DirectoryInterface;

[ScriptType("SP.Directory.UserRequestSchema", ServerTypeId = "{81fd8be1-4bf8-46fb-8f0f-e9ef6cc69855}")]
public class UserRequestSchema : ClientObject
{
	[Remote]
	public IList<LinkRequestSchema> Links
	{
		get
		{
			CheckUninitializedProperty("Links");
			return (IList<LinkRequestSchema>)base.ObjectData.Properties["Links"];
		}
		set
		{
			base.ObjectData.Properties["Links"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Links", value));
			}
		}
	}

	[Remote]
	public IList<string> Properties
	{
		get
		{
			CheckUninitializedProperty("Properties");
			return (IList<string>)base.ObjectData.Properties["Properties"];
		}
		set
		{
			base.ObjectData.Properties["Properties"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Properties", value));
			}
		}
	}

	[Remote]
	public IList<string> Resources
	{
		get
		{
			CheckUninitializedProperty("Resources");
			return (IList<string>)base.ObjectData.Properties["Resources"];
		}
		set
		{
			base.ObjectData.Properties["Resources"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Resources", value));
			}
		}
	}

	public UserRequestSchema(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{81fd8be1-4bf8-46fb-8f0f-e9ef6cc69855}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public UserRequestSchema(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Links":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Links"] = reader.ReadList<LinkRequestSchema>();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Properties"] = reader.ReadList<string>();
			break;
		case "Resources":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Resources"] = reader.ReadList<string>();
			break;
		}
		return flag;
	}
}
