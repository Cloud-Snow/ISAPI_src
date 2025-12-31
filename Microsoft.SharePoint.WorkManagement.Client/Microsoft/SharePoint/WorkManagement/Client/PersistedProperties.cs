using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.PersistedProperties", ServerTypeId = "{c05ebf4c-f2c5-4167-9043-f21c4e1b682d}")]
public sealed class PersistedProperties : ClientObject
{
	[Remote]
	public int[] FilteredLocationIds
	{
		get
		{
			CheckUninitializedProperty("FilteredLocationIds");
			return (int[])base.ObjectData.Properties["FilteredLocationIds"];
		}
		set
		{
			base.ObjectData.Properties["FilteredLocationIds"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FilteredLocationIds", value));
			}
		}
	}

	[Remote]
	public bool GroupByProjects
	{
		get
		{
			CheckUninitializedProperty("GroupByProjects");
			return (bool)base.ObjectData.Properties["GroupByProjects"];
		}
		set
		{
			base.ObjectData.Properties["GroupByProjects"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "GroupByProjects", value));
			}
		}
	}

	[Remote]
	public bool HasShownMarkAsImportantCallout
	{
		get
		{
			CheckUninitializedProperty("HasShownMarkAsImportantCallout");
			return (bool)base.ObjectData.Properties["HasShownMarkAsImportantCallout"];
		}
		set
		{
			base.ObjectData.Properties["HasShownMarkAsImportantCallout"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "HasShownMarkAsImportantCallout", value));
			}
		}
	}

	[Remote]
	public bool HasShownTaskListTooLongNotification
	{
		get
		{
			CheckUninitializedProperty("HasShownTaskListTooLongNotification");
			return (bool)base.ObjectData.Properties["HasShownTaskListTooLongNotification"];
		}
		set
		{
			base.ObjectData.Properties["HasShownTaskListTooLongNotification"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "HasShownTaskListTooLongNotification", value));
			}
		}
	}

	[Remote]
	public string QuickLaunchLandingPage
	{
		get
		{
			CheckUninitializedProperty("QuickLaunchLandingPage");
			return (string)base.ObjectData.Properties["QuickLaunchLandingPage"];
		}
		set
		{
			base.ObjectData.Properties["QuickLaunchLandingPage"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "QuickLaunchLandingPage", value));
			}
		}
	}

	public PersistedProperties(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{c05ebf4c-f2c5-4167-9043-f21c4e1b682d}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PersistedProperties(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "FilteredLocationIds":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["FilteredLocationIds"] = reader.ReadInt32Array();
			break;
		case "GroupByProjects":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["GroupByProjects"] = reader.ReadBoolean();
			break;
		case "HasShownMarkAsImportantCallout":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasShownMarkAsImportantCallout"] = reader.ReadBoolean();
			break;
		case "HasShownTaskListTooLongNotification":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HasShownTaskListTooLongNotification"] = reader.ReadBoolean();
			break;
		case "QuickLaunchLandingPage":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["QuickLaunchLandingPage"] = reader.ReadString();
			break;
		}
		return flag;
	}
}
