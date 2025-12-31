using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.PublishedTaskLink", ServerTypeId = "{9d43e6cb-ea49-439d-9e78-4ccf47cef42f}")]
public class PublishedTaskLink : TaskLink
{
	[Remote]
	public DependencyType DependencyType
	{
		get
		{
			CheckUninitializedProperty("DependencyType");
			return (DependencyType)base.ObjectData.Properties["DependencyType"];
		}
	}

	[Remote]
	public PublishedTask End
	{
		get
		{
			PublishedTask publishedTask;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("End", out var value))
			{
				publishedTask = (PublishedTask)value;
			}
			else
			{
				publishedTask = new PublishedTask(base.Context, new ObjectPathProperty(base.Context, base.Path, "End"));
				base.ObjectData.ClientObjectProperties["End"] = publishedTask;
			}
			return publishedTask;
		}
	}

	[Remote]
	public PublishedTask Start
	{
		get
		{
			PublishedTask publishedTask;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Start", out var value))
			{
				publishedTask = (PublishedTask)value;
			}
			else
			{
				publishedTask = new PublishedTask(base.Context, new ObjectPathProperty(base.Context, base.Path, "Start"));
				base.ObjectData.ClientObjectProperties["Start"] = publishedTask;
			}
			return publishedTask;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishedTaskLink(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "DependencyType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DependencyType"] = reader.ReadEnum<DependencyType>();
			break;
		case "End":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("End", End, reader);
			End.FromJson(reader);
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Start", Start, reader);
			Start.FromJson(reader);
			break;
		}
		return flag;
	}
}
