using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.WorkManagement.Client;

[ScriptType("SP.WorkManagement.OM.TaskFilter", ServerTypeId = "{3188516d-d569-40f8-8c01-1d48fbf5243c}")]
public sealed class TaskFilter : ClientObject
{
	[Remote]
	public BooleanCriterion CompletedCriterion
	{
		get
		{
			BooleanCriterion booleanCriterion;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CompletedCriterion", out var value))
			{
				booleanCriterion = (BooleanCriterion)value;
			}
			else
			{
				booleanCriterion = new BooleanCriterion(base.Context, new ObjectPathProperty(base.Context, base.Path, "CompletedCriterion"));
				base.ObjectData.ClientObjectProperties["CompletedCriterion"] = booleanCriterion;
			}
			return booleanCriterion;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["CompletedCriterion"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CompletedCriterion", value));
			}
		}
	}

	[Remote]
	public CriterionConcatType CriterionConcatType
	{
		get
		{
			CheckUninitializedProperty("CriterionConcatType");
			return (CriterionConcatType)base.ObjectData.Properties["CriterionConcatType"];
		}
		set
		{
			base.ObjectData.Properties["CriterionConcatType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CriterionConcatType", value));
			}
		}
	}

	[Remote]
	public DateRangeCriterion DueDateRangeCriterion
	{
		get
		{
			DateRangeCriterion dateRangeCriterion;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("DueDateRangeCriterion", out var value))
			{
				dateRangeCriterion = (DateRangeCriterion)value;
			}
			else
			{
				dateRangeCriterion = new DateRangeCriterion(base.Context, new ObjectPathProperty(base.Context, base.Path, "DueDateRangeCriterion"));
				base.ObjectData.ClientObjectProperties["DueDateRangeCriterion"] = dateRangeCriterion;
			}
			return dateRangeCriterion;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["DueDateRangeCriterion"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DueDateRangeCriterion", value));
			}
		}
	}

	[Remote]
	public int[] IdsToFilterBy
	{
		get
		{
			CheckUninitializedProperty("IdsToFilterBy");
			return (int[])base.ObjectData.Properties["IdsToFilterBy"];
		}
		set
		{
			base.ObjectData.Properties["IdsToFilterBy"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IdsToFilterBy", value));
			}
		}
	}

	[Remote]
	public BooleanCriterion IsNewCriterion
	{
		get
		{
			BooleanCriterion booleanCriterion;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("IsNewCriterion", out var value))
			{
				booleanCriterion = (BooleanCriterion)value;
			}
			else
			{
				booleanCriterion = new BooleanCriterion(base.Context, new ObjectPathProperty(base.Context, base.Path, "IsNewCriterion"));
				base.ObjectData.ClientObjectProperties["IsNewCriterion"] = booleanCriterion;
			}
			return booleanCriterion;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["IsNewCriterion"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsNewCriterion", value));
			}
		}
	}

	[Remote]
	public NameCriterion NameCriterion
	{
		get
		{
			NameCriterion nameCriterion;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("NameCriterion", out var value))
			{
				nameCriterion = (NameCriterion)value;
			}
			else
			{
				nameCriterion = new NameCriterion(base.Context, new ObjectPathProperty(base.Context, base.Path, "NameCriterion"));
				base.ObjectData.ClientObjectProperties["NameCriterion"] = nameCriterion;
			}
			return nameCriterion;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["NameCriterion"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "NameCriterion", value));
			}
		}
	}

	[Remote]
	public DateRangeCriterion StartDateRangeCriterion
	{
		get
		{
			DateRangeCriterion dateRangeCriterion;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("StartDateRangeCriterion", out var value))
			{
				dateRangeCriterion = (DateRangeCriterion)value;
			}
			else
			{
				dateRangeCriterion = new DateRangeCriterion(base.Context, new ObjectPathProperty(base.Context, base.Path, "StartDateRangeCriterion"));
				base.ObjectData.ClientObjectProperties["StartDateRangeCriterion"] = dateRangeCriterion;
			}
			return dateRangeCriterion;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["StartDateRangeCriterion"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StartDateRangeCriterion", value));
			}
		}
	}

	public TaskFilter(ClientRuntimeContext context)
		: this(context, new ObjectPathConstructor(context, "{3188516d-d569-40f8-8c01-1d48fbf5243c}", null))
	{
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public TaskFilter(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "CompletedCriterion":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CompletedCriterion", CompletedCriterion, reader);
			CompletedCriterion.FromJson(reader);
			break;
		case "CriterionConcatType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CriterionConcatType"] = reader.ReadEnum<CriterionConcatType>();
			break;
		case "DueDateRangeCriterion":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("DueDateRangeCriterion", DueDateRangeCriterion, reader);
			DueDateRangeCriterion.FromJson(reader);
			break;
		case "IdsToFilterBy":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IdsToFilterBy"] = reader.ReadInt32Array();
			break;
		case "IsNewCriterion":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("IsNewCriterion", IsNewCriterion, reader);
			IsNewCriterion.FromJson(reader);
			break;
		case "NameCriterion":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("NameCriterion", NameCriterion, reader);
			NameCriterion.FromJson(reader);
			break;
		case "StartDateRangeCriterion":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("StartDateRangeCriterion", StartDateRangeCriterion, reader);
			StartDateRangeCriterion.FromJson(reader);
			break;
		}
		return flag;
	}
}
