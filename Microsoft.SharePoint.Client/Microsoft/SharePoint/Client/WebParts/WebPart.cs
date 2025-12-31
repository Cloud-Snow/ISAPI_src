using System.ComponentModel;

namespace Microsoft.SharePoint.Client.WebParts;

[ScriptType("SP.WebParts.WebPart", ServerTypeId = "{612a6bd9-6c99-43c9-813a-8d7e19702118}")]
public class WebPart : ClientObject
{
	[Remote]
	public bool Hidden
	{
		get
		{
			CheckUninitializedProperty("Hidden");
			return (bool)base.ObjectData.Properties["Hidden"];
		}
		set
		{
			base.ObjectData.Properties["Hidden"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Hidden", value));
			}
		}
	}

	[Remote]
	public bool IsClosed
	{
		get
		{
			CheckUninitializedProperty("IsClosed");
			return (bool)base.ObjectData.Properties["IsClosed"];
		}
	}

	[Remote]
	public PropertyValues Properties
	{
		get
		{
			PropertyValues propertyValues;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Properties", out var value))
			{
				propertyValues = (PropertyValues)value;
			}
			else
			{
				propertyValues = new PropertyValues(base.Context, new ObjectPathProperty(base.Context, base.Path, "Properties"));
				base.ObjectData.ClientObjectProperties["Properties"] = propertyValues;
			}
			return propertyValues;
		}
	}

	[Remote]
	public string Subtitle
	{
		get
		{
			CheckUninitializedProperty("Subtitle");
			return (string)base.ObjectData.Properties["Subtitle"];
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

	[Remote]
	public string TitleUrl
	{
		get
		{
			CheckUninitializedProperty("TitleUrl");
			return (string)base.ObjectData.Properties["TitleUrl"];
		}
		set
		{
			base.ObjectData.Properties["TitleUrl"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TitleUrl", value));
			}
		}
	}

	[Remote]
	public int ZoneIndex
	{
		get
		{
			CheckUninitializedProperty("ZoneIndex");
			return (int)base.ObjectData.Properties["ZoneIndex"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public WebPart(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Hidden":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Hidden"] = reader.ReadBoolean();
			break;
		case "IsClosed":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsClosed"] = reader.ReadBoolean();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Properties", Properties, reader);
			Properties.FromJson(reader);
			break;
		case "Subtitle":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Subtitle"] = reader.ReadString();
			break;
		case "Title":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Title"] = reader.ReadString();
			break;
		case "TitleUrl":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TitleUrl"] = reader.ReadString();
			break;
		case "ZoneIndex":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ZoneIndex"] = reader.ReadInt32();
			break;
		}
		return flag;
	}
}
