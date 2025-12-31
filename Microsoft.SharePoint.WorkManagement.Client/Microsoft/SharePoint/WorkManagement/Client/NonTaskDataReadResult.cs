using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.NonTaskDataReadResult", ServerTypeId = "{d1a564b4-5e35-4a5b-92b6-99dc85dacda4}")]
public class NonTaskDataReadResult : ClientObject
{
	[Remote]
	public LocationClientCollection AllLocatons
	{
		get
		{
			LocationClientCollection locationClientCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("AllLocatons", out var value))
			{
				locationClientCollection = (LocationClientCollection)value;
			}
			else
			{
				locationClientCollection = new LocationClientCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "AllLocatons"));
				base.ObjectData.ClientObjectProperties["AllLocatons"] = locationClientCollection;
			}
			return locationClientCollection;
		}
	}

	[Remote]
	public PersistedProperties PersistedProperties
	{
		get
		{
			PersistedProperties persistedProperties;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("PersistedProperties", out var value))
			{
				persistedProperties = (PersistedProperties)value;
			}
			else
			{
				persistedProperties = new PersistedProperties(base.Context, new ObjectPathProperty(base.Context, base.Path, "PersistedProperties"));
				base.ObjectData.ClientObjectProperties["PersistedProperties"] = persistedProperties;
			}
			return persistedProperties;
		}
	}

	[Remote]
	public RefreshHistory RefreshHistory
	{
		get
		{
			RefreshHistory refreshHistory;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RefreshHistory", out var value))
			{
				refreshHistory = (RefreshHistory)value;
			}
			else
			{
				refreshHistory = new RefreshHistory(base.Context, new ObjectPathProperty(base.Context, base.Path, "RefreshHistory"));
				base.ObjectData.ClientObjectProperties["RefreshHistory"] = refreshHistory;
			}
			return refreshHistory;
		}
	}

	[Remote]
	public DashboardScriptExtensionInfoClientCollection ScriptExtensions
	{
		get
		{
			DashboardScriptExtensionInfoClientCollection dashboardScriptExtensionInfoClientCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ScriptExtensions", out var value))
			{
				dashboardScriptExtensionInfoClientCollection = (DashboardScriptExtensionInfoClientCollection)value;
			}
			else
			{
				dashboardScriptExtensionInfoClientCollection = new DashboardScriptExtensionInfoClientCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ScriptExtensions"));
				base.ObjectData.ClientObjectProperties["ScriptExtensions"] = dashboardScriptExtensionInfoClientCollection;
			}
			return dashboardScriptExtensionInfoClientCollection;
		}
	}

	[Remote]
	public UserSettings UserSettings
	{
		get
		{
			UserSettings userSettings;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("UserSettings", out var value))
			{
				userSettings = (UserSettings)value;
			}
			else
			{
				userSettings = new UserSettings(base.Context, new ObjectPathProperty(base.Context, base.Path, "UserSettings"));
				base.ObjectData.ClientObjectProperties["UserSettings"] = userSettings;
			}
			return userSettings;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public NonTaskDataReadResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AllLocatons":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("AllLocatons", AllLocatons, reader);
			AllLocatons.FromJson(reader);
			break;
		case "PersistedProperties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("PersistedProperties", PersistedProperties, reader);
			PersistedProperties.FromJson(reader);
			break;
		case "RefreshHistory":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RefreshHistory", RefreshHistory, reader);
			RefreshHistory.FromJson(reader);
			break;
		case "ScriptExtensions":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ScriptExtensions", ScriptExtensions, reader);
			ScriptExtensions.FromJson(reader);
			break;
		case "UserSettings":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("UserSettings", UserSettings, reader);
			UserSettings.FromJson(reader);
			break;
		}
		return flag;
	}
}
