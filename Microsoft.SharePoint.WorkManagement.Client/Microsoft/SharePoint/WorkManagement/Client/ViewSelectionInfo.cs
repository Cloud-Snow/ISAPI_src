using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.ViewSelectionInfo", ServerTypeId = "{9c4b64c1-8722-45c0-9d9d-e61c2f36bb44}")]
public sealed class ViewSelectionInfo : ClientObject
{
	[Remote]
	public int Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (int)base.ObjectData.Properties["Id"];
		}
		set
		{
			base.ObjectData.Properties["Id"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Id", value));
			}
		}
	}

	[Remote]
	public string Image
	{
		get
		{
			CheckUninitializedProperty("Image");
			return (string)base.ObjectData.Properties["Image"];
		}
		set
		{
			base.ObjectData.Properties["Image"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Image", value));
			}
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
		}
		set
		{
			base.ObjectData.Properties["Name"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Name", value));
			}
		}
	}

	public ViewSelectionInfo(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{9c4b64c1-8722-45c0-9d9d-e61c2f36bb44}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public ViewSelectionInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadInt32();
			break;
		case "Image":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Image"] = reader.ReadString();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
