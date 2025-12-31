using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.RefreshHealthInfo", ServerTypeId = "{8febd942-9cc1-47c0-9153-02a636bfd5df}")]
public sealed class RefreshHealthInfo : ClientObject
{
	[Remote]
	public DateTime LatestRefreshTime
	{
		get
		{
			CheckUninitializedProperty("LatestRefreshTime");
			return (DateTime)base.ObjectData.Properties["LatestRefreshTime"];
		}
		set
		{
			base.ObjectData.Properties["LatestRefreshTime"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LatestRefreshTime", value));
			}
		}
	}

	[Remote]
	public int NewTasks
	{
		get
		{
			CheckUninitializedProperty("NewTasks");
			return (int)base.ObjectData.Properties["NewTasks"];
		}
		set
		{
			base.ObjectData.Properties["NewTasks"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NewTasks", value));
			}
		}
	}

	[Remote]
	public ProviderErrorInfoClientCollection ProviderErrors
	{
		get
		{
			ProviderErrorInfoClientCollection providerErrorInfoClientCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ProviderErrors", out var value))
			{
				providerErrorInfoClientCollection = (ProviderErrorInfoClientCollection)value;
			}
			else
			{
				providerErrorInfoClientCollection = new ProviderErrorInfoClientCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ProviderErrors"));
				base.ObjectData.ClientObjectProperties["ProviderErrors"] = providerErrorInfoClientCollection;
			}
			return providerErrorInfoClientCollection;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["ProviderErrors"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProviderErrors", value));
			}
		}
	}

	[Remote]
	public bool Succeeded
	{
		get
		{
			CheckUninitializedProperty("Succeeded");
			return (bool)base.ObjectData.Properties["Succeeded"];
		}
		set
		{
			base.ObjectData.Properties["Succeeded"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Succeeded", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RefreshHealthInfo(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "LatestRefreshTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LatestRefreshTime"] = reader.ReadDateTime();
			break;
		case "NewTasks":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["NewTasks"] = reader.ReadInt32();
			break;
		case "ProviderErrors":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ProviderErrors", ProviderErrors, reader);
			ProviderErrors.FromJson(reader);
			break;
		case "Succeeded":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Succeeded"] = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}
