using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Publishing;

[ScriptType("SP.Publishing.AddinPlugin", ServerTypeId = "{698097b9-bbe7-4c07-a37b-23e2f07bc9a4}")]
public class AddinPlugin : ClientObject
{
	[Remote]
	public string Description
	{
		get
		{
			CheckUninitializedProperty("Description");
			return (string)base.ObjectData.Properties["Description"];
		}
		set
		{
			base.ObjectData.Properties["Description"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Description", value));
			}
		}
	}

	[Remote]
	public string Markup
	{
		get
		{
			CheckUninitializedProperty("Markup");
			return (string)base.ObjectData.Properties["Markup"];
		}
		set
		{
			base.ObjectData.Properties["Markup"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Markup", value));
			}
		}
	}

	[Remote]
	public string Title
	{
		get
		{
			CheckUninitializedProperty("Title");
			return (string)base.ObjectData.Properties["Title"];
		}
		set
		{
			base.ObjectData.Properties["Title"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Title", value));
			}
		}
	}

	public AddinPlugin(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{698097b9-bbe7-4c07-a37b-23e2f07bc9a4}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public AddinPlugin(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Description":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Description"] = reader.ReadString();
			break;
		case "Markup":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Markup"] = reader.ReadString();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
