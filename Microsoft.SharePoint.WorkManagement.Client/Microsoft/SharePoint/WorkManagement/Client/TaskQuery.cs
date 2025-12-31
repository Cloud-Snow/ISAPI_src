using System;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.TaskQuery", ServerTypeId = "{70c9591d-9a78-404a-9fe8-b50b1e02cd93}")]
public sealed class TaskQuery : ClientObject
{
	[Remote]
	public CustomAttributeFilter CustomAttributeFilter
	{
		get
		{
			CustomAttributeFilter customAttributeFilter;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CustomAttributeFilter", out var value))
			{
				customAttributeFilter = (CustomAttributeFilter)value;
			}
			else
			{
				customAttributeFilter = new CustomAttributeFilter(base.Context, new ObjectPathProperty(base.Context, base.Path, "CustomAttributeFilter"));
				base.ObjectData.ClientObjectProperties["CustomAttributeFilter"] = customAttributeFilter;
			}
			return customAttributeFilter;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["CustomAttributeFilter"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CustomAttributeFilter", value));
			}
		}
	}

	[Remote]
	public TaskFilter FieldFilter
	{
		get
		{
			TaskFilter taskFilter;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("FieldFilter", out var value))
			{
				taskFilter = (TaskFilter)value;
			}
			else
			{
				taskFilter = new TaskFilter(base.Context, new ObjectPathProperty(base.Context, base.Path, "FieldFilter"));
				base.ObjectData.ClientObjectProperties["FieldFilter"] = taskFilter;
			}
			return taskFilter;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["FieldFilter"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "FieldFilter", value));
			}
		}
	}

	[Remote]
	public string KeywordFilter
	{
		get
		{
			CheckUninitializedProperty("KeywordFilter");
			return (string)base.ObjectData.Properties["KeywordFilter"];
		}
		set
		{
			base.ObjectData.Properties["KeywordFilter"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "KeywordFilter", value));
			}
		}
	}

	[Remote]
	public DateRangeCriterion LastModifiedDateRangeFilter
	{
		get
		{
			DateRangeCriterion dateRangeCriterion;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("LastModifiedDateRangeFilter", out var value))
			{
				dateRangeCriterion = (DateRangeCriterion)value;
			}
			else
			{
				dateRangeCriterion = new DateRangeCriterion(base.Context, new ObjectPathProperty(base.Context, base.Path, "LastModifiedDateRangeFilter"));
				base.ObjectData.ClientObjectProperties["LastModifiedDateRangeFilter"] = dateRangeCriterion;
			}
			return dateRangeCriterion;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["LastModifiedDateRangeFilter"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LastModifiedDateRangeFilter", value));
			}
		}
	}

	[Remote]
	public DateTime LastQueryTime
	{
		get
		{
			CheckUninitializedProperty("LastQueryTime");
			return (DateTime)base.ObjectData.Properties["LastQueryTime"];
		}
		set
		{
			base.ObjectData.Properties["LastQueryTime"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LastQueryTime", value));
			}
		}
	}

	[Remote]
	public LocationFilter LocationFilter
	{
		get
		{
			LocationFilter locationFilter;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("LocationFilter", out var value))
			{
				locationFilter = (LocationFilter)value;
			}
			else
			{
				locationFilter = new LocationFilter(base.Context, new ObjectPathProperty(base.Context, base.Path, "LocationFilter"));
				base.ObjectData.ClientObjectProperties["LocationFilter"] = locationFilter;
			}
			return locationFilter;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["LocationFilter"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "LocationFilter", value));
			}
		}
	}

	[Remote]
	public PinnedState PinnedFilter
	{
		get
		{
			CheckUninitializedProperty("PinnedFilter");
			return (PinnedState)base.ObjectData.Properties["PinnedFilter"];
		}
		set
		{
			base.ObjectData.Properties["PinnedFilter"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "PinnedFilter", value));
			}
		}
	}

	public TaskQuery(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{70c9591d-9a78-404a-9fe8-b50b1e02cd93}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaskQuery(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CustomAttributeFilter":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CustomAttributeFilter", CustomAttributeFilter, reader);
			CustomAttributeFilter.FromJson(reader);
			break;
		case "FieldFilter":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("FieldFilter", FieldFilter, reader);
			FieldFilter.FromJson(reader);
			break;
		case "KeywordFilter":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["KeywordFilter"] = reader.ReadString();
			break;
		case "LastModifiedDateRangeFilter":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("LastModifiedDateRangeFilter", LastModifiedDateRangeFilter, reader);
			LastModifiedDateRangeFilter.FromJson(reader);
			break;
		case "LastQueryTime":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["LastQueryTime"] = reader.ReadDateTime();
			break;
		case "LocationFilter":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("LocationFilter", LocationFilter, reader);
			LocationFilter.FromJson(reader);
			break;
		case "PinnedFilter":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["PinnedFilter"] = reader.ReadEnum<PinnedState>();
			break;
		}
		return flag;
	}
}
