using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.LocationFilter", ServerTypeId = "{d9ce752e-01ed-4872-b4da-fc362038fbf0}")]
public sealed class LocationFilter : ClientObject
{
	[Remote]
	public bool IncludeUncategorizedTasks
	{
		get
		{
			CheckUninitializedProperty("IncludeUncategorizedTasks");
			return (bool)base.ObjectData.Properties["IncludeUncategorizedTasks"];
		}
		set
		{
			base.ObjectData.Properties["IncludeUncategorizedTasks"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IncludeUncategorizedTasks", value));
			}
		}
	}

	[Remote]
	public int[] LocationKeys
	{
		get
		{
			CheckUninitializedProperty("LocationKeys");
			return (int[])base.ObjectData.Properties["LocationKeys"];
		}
		set
		{
			base.ObjectData.Properties["LocationKeys"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LocationKeys", value));
			}
		}
	}

	public LocationFilter(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{d9ce752e-01ed-4872-b4da-fc362038fbf0}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public LocationFilter(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "IncludeUncategorizedTasks":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IncludeUncategorizedTasks"] = reader.ReadBoolean();
			break;
		case "LocationKeys":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LocationKeys"] = reader.ReadInt32Array();
			break;
		}
		return flag;
	}
}
