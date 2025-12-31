using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.RefreshResult", ServerTypeId = "{af042356-0857-4f34-b227-2e0b90956e3f}")]
public sealed class RefreshResult : ClientObject
{
	[Remote]
	public RefreshState AggregatorRefreshState
	{
		get
		{
			CheckUninitializedProperty("AggregatorRefreshState");
			return (RefreshState)base.ObjectData.Properties["AggregatorRefreshState"];
		}
		set
		{
			base.ObjectData.Properties["AggregatorRefreshState"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "AggregatorRefreshState", value));
			}
		}
	}

	[Remote]
	public string CorrelationId
	{
		get
		{
			CheckUninitializedProperty("CorrelationId");
			return (string)base.ObjectData.Properties["CorrelationId"];
		}
		set
		{
			base.ObjectData.Properties["CorrelationId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CorrelationId", value));
			}
		}
	}

	[Remote]
	public ProviderRefreshStatusClientCollection ProviderStatuses
	{
		get
		{
			ProviderRefreshStatusClientCollection providerRefreshStatusClientCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ProviderStatuses", out var value))
			{
				providerRefreshStatusClientCollection = (ProviderRefreshStatusClientCollection)value;
			}
			else
			{
				providerRefreshStatusClientCollection = new ProviderRefreshStatusClientCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ProviderStatuses"));
				base.ObjectData.ClientObjectProperties["ProviderStatuses"] = providerRefreshStatusClientCollection;
			}
			return providerRefreshStatusClientCollection;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["ProviderStatuses"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ProviderStatuses", value));
			}
		}
	}

	[Remote]
	public DateTime RefreshFinished
	{
		get
		{
			CheckUninitializedProperty("RefreshFinished");
			return (DateTime)base.ObjectData.Properties["RefreshFinished"];
		}
		set
		{
			base.ObjectData.Properties["RefreshFinished"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RefreshFinished", value));
			}
		}
	}

	[Remote]
	public int RefreshId
	{
		get
		{
			CheckUninitializedProperty("RefreshId");
			return (int)base.ObjectData.Properties["RefreshId"];
		}
		set
		{
			base.ObjectData.Properties["RefreshId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RefreshId", value));
			}
		}
	}

	[Remote]
	public LocationUpdateResultClientCollection TaskChangesByLocation
	{
		get
		{
			LocationUpdateResultClientCollection locationUpdateResultClientCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TaskChangesByLocation", out var value))
			{
				locationUpdateResultClientCollection = (LocationUpdateResultClientCollection)value;
			}
			else
			{
				locationUpdateResultClientCollection = new LocationUpdateResultClientCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "TaskChangesByLocation"));
				base.ObjectData.ClientObjectProperties["TaskChangesByLocation"] = locationUpdateResultClientCollection;
			}
			return locationUpdateResultClientCollection;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["TaskChangesByLocation"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TaskChangesByLocation", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public RefreshResult(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "AggregatorRefreshState":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["AggregatorRefreshState"] = reader.ReadEnum<RefreshState>();
			break;
		case "CorrelationId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CorrelationId"] = reader.ReadString();
			break;
		case "ProviderStatuses":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ProviderStatuses", ProviderStatuses, reader);
			ProviderStatuses.FromJson(reader);
			break;
		case "RefreshFinished":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RefreshFinished"] = reader.ReadDateTime();
			break;
		case "RefreshId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["RefreshId"] = reader.ReadInt32();
			break;
		case "TaskChangesByLocation":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TaskChangesByLocation", TaskChangesByLocation, reader);
			TaskChangesByLocation.FromJson(reader);
			break;
		}
		return flag;
	}
}
