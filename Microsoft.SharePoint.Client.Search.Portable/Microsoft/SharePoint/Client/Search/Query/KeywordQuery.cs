using System.ComponentModel;

namespace Microsoft.SharePoint.Client.Search.Query;

[ScriptType("Microsoft.SharePoint.Client.Search.Query.KeywordQuery", ServerTypeId = "{80173281-fffd-47b6-9a49-312e06ff8428}")]
public sealed class KeywordQuery : Query
{
	[Remote]
	public string CollapseSpecification
	{
		get
		{
			CheckUninitializedProperty("CollapseSpecification");
			return (string)base.ObjectData.Properties["CollapseSpecification"];
		}
		set
		{
			base.ObjectData.Properties["CollapseSpecification"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CollapseSpecification", value));
			}
		}
	}

	[Remote]
	public bool EnableSorting
	{
		get
		{
			CheckUninitializedProperty("EnableSorting");
			return (bool)base.ObjectData.Properties["EnableSorting"];
		}
		set
		{
			base.ObjectData.Properties["EnableSorting"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "EnableSorting", value));
			}
		}
	}

	[Remote]
	public string HiddenConstraints
	{
		get
		{
			CheckUninitializedProperty("HiddenConstraints");
			return (string)base.ObjectData.Properties["HiddenConstraints"];
		}
		set
		{
			base.ObjectData.Properties["HiddenConstraints"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "HiddenConstraints", value));
			}
		}
	}

	[Remote]
	public KeywordQueryProperties Properties
	{
		get
		{
			KeywordQueryProperties keywordQueryProperties;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Properties", out var value))
			{
				keywordQueryProperties = (KeywordQueryProperties)value;
			}
			else
			{
				keywordQueryProperties = new KeywordQueryProperties(base.Context, new ObjectPathProperty(base.Context, base.Path, "Properties"));
				base.ObjectData.ClientObjectProperties["Properties"] = keywordQueryProperties;
			}
			return keywordQueryProperties;
		}
	}

	[Remote]
	public StringCollection RefinementFilters
	{
		get
		{
			StringCollection stringCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("RefinementFilters", out var value))
			{
				stringCollection = (StringCollection)value;
			}
			else
			{
				stringCollection = new StringCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "RefinementFilters"));
				base.ObjectData.ClientObjectProperties["RefinementFilters"] = stringCollection;
			}
			return stringCollection;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["RefinementFilters"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "RefinementFilters", value));
			}
		}
	}

	[Remote]
	public string Refiners
	{
		get
		{
			CheckUninitializedProperty("Refiners");
			return (string)base.ObjectData.Properties["Refiners"];
		}
		set
		{
			base.ObjectData.Properties["Refiners"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Refiners", value));
			}
		}
	}

	[Remote]
	public ReorderingRuleCollection ReorderingRules
	{
		get
		{
			ReorderingRuleCollection reorderingRuleCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ReorderingRules", out var value))
			{
				reorderingRuleCollection = (ReorderingRuleCollection)value;
			}
			else
			{
				reorderingRuleCollection = new ReorderingRuleCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ReorderingRules"));
				base.ObjectData.ClientObjectProperties["ReorderingRules"] = reorderingRuleCollection;
			}
			return reorderingRuleCollection;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["ReorderingRules"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ReorderingRules", value));
			}
		}
	}

	[Remote]
	public StringCollection SelectProperties
	{
		get
		{
			StringCollection stringCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SelectProperties", out var value))
			{
				stringCollection = (StringCollection)value;
			}
			else
			{
				stringCollection = new StringCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "SelectProperties"));
				base.ObjectData.ClientObjectProperties["SelectProperties"] = stringCollection;
			}
			return stringCollection;
		}
	}

	[Remote]
	public SortCollection SortList
	{
		get
		{
			SortCollection sortCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("SortList", out var value))
			{
				sortCollection = (SortCollection)value;
			}
			else
			{
				sortCollection = new SortCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "SortList"));
				base.ObjectData.ClientObjectProperties["SortList"] = sortCollection;
			}
			return sortCollection;
		}
	}

	[Remote]
	public int TimeZoneId
	{
		get
		{
			CheckUninitializedProperty("TimeZoneId");
			return (int)base.ObjectData.Properties["TimeZoneId"];
		}
		set
		{
			base.ObjectData.Properties["TimeZoneId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TimeZoneId", value));
			}
		}
	}

	[Remote]
	public long TrimDuplicatesIncludeId
	{
		get
		{
			CheckUninitializedProperty("TrimDuplicatesIncludeId");
			return (long)base.ObjectData.Properties["TrimDuplicatesIncludeId"];
		}
		set
		{
			base.ObjectData.Properties["TrimDuplicatesIncludeId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TrimDuplicatesIncludeId", value));
			}
		}
	}

	public KeywordQuery(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{80173281-fffd-47b6-9a49-312e06ff8428}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public KeywordQuery(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CollapseSpecification":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CollapseSpecification"] = reader.ReadString();
			break;
		case "EnableSorting":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["EnableSorting"] = reader.ReadBoolean();
			break;
		case "HiddenConstraints":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HiddenConstraints"] = reader.ReadString();
			break;
		case "Properties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Properties", Properties, reader);
			Properties.FromJson(reader);
			break;
		case "RefinementFilters":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("RefinementFilters", RefinementFilters, reader);
			RefinementFilters.FromJson(reader);
			break;
		case "Refiners":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Refiners"] = reader.ReadString();
			break;
		case "ReorderingRules":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ReorderingRules", ReorderingRules, reader);
			ReorderingRules.FromJson(reader);
			break;
		case "SelectProperties":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SelectProperties", SelectProperties, reader);
			SelectProperties.FromJson(reader);
			break;
		case "SortList":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("SortList", SortList, reader);
			SortList.FromJson(reader);
			break;
		case "TimeZoneId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TimeZoneId"] = reader.ReadInt32();
			break;
		case "TrimDuplicatesIncludeId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TrimDuplicatesIncludeId"] = reader.ReadInt64();
			break;
		}
		return flag;
	}
}
