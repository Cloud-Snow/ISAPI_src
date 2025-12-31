using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.DraftProjectResource", ServerTypeId = "{7c605b45-1710-4752-822b-92d287a5265b}")]
public class DraftProjectResource : ProjectResource
{
	public Dictionary<string, object> FieldValues
	{
		get
		{
			Dictionary<string, object> dictionary = null;
			object value = null;
			if (base.ObjectData.MethodReturnObjects.TryGetValue("$m_dict", out value))
			{
				dictionary = value as Dictionary<string, object>;
			}
			if (dictionary == null)
			{
				dictionary = new Dictionary<string, object>();
				base.ObjectData.MethodReturnObjects["$m_dict"] = dictionary;
			}
			return dictionary;
		}
	}

	public object this[string fieldName]
	{
		[PseudoRemote(Name = "GetFieldValue")]
		get
		{
			return GetFieldValue(fieldName);
		}
		[Remote(Name = "SetCustomFieldValue")]
		set
		{
			SetCustomFieldValue(fieldName, value);
		}
	}

	[Remote]
	public DraftAssignmentCollection Assignments
	{
		get
		{
			DraftAssignmentCollection draftAssignmentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Assignments", out var value))
			{
				draftAssignmentCollection = (DraftAssignmentCollection)value;
			}
			else
			{
				draftAssignmentCollection = new DraftAssignmentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Assignments"));
				base.ObjectData.ClientObjectProperties["Assignments"] = draftAssignmentCollection;
			}
			return draftAssignmentCollection;
		}
	}

	[Remote]
	public bool CanLevel
	{
		get
		{
			CheckUninitializedProperty("CanLevel");
			return (bool)base.ObjectData.Properties["CanLevel"];
		}
		set
		{
			base.ObjectData.Properties["CanLevel"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CanLevel", value));
			}
		}
	}

	[Remote]
	public string Code
	{
		get
		{
			CheckUninitializedProperty("Code");
			return (string)base.ObjectData.Properties["Code"];
		}
		set
		{
			base.ObjectData.Properties["Code"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Code", value));
			}
		}
	}

	[Remote]
	public AccrueAt CostAccrual
	{
		get
		{
			CheckUninitializedProperty("CostAccrual");
			return (AccrueAt)base.ObjectData.Properties["CostAccrual"];
		}
		set
		{
			base.ObjectData.Properties["CostAccrual"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CostAccrual", value));
			}
		}
	}

	[Remote]
	public string CostCenter
	{
		get
		{
			CheckUninitializedProperty("CostCenter");
			return (string)base.ObjectData.Properties["CostCenter"];
		}
		set
		{
			base.ObjectData.Properties["CostCenter"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CostCenter", value));
			}
		}
	}

	[Remote]
	public double CostPerUse
	{
		get
		{
			CheckUninitializedProperty("CostPerUse");
			return (double)base.ObjectData.Properties["CostPerUse"];
		}
		set
		{
			base.ObjectData.Properties["CostPerUse"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "CostPerUse", value));
			}
		}
	}

	[Remote]
	public User DefaultAssignmentOwner
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("DefaultAssignmentOwner", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "DefaultAssignmentOwner"));
				base.ObjectData.ClientObjectProperties["DefaultAssignmentOwner"] = user;
			}
			return user;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["DefaultAssignmentOwner"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultAssignmentOwner", value));
			}
		}
	}

	[Remote]
	public BookingType DefaultBookingType
	{
		get
		{
			CheckUninitializedProperty("DefaultBookingType");
			return (BookingType)base.ObjectData.Properties["DefaultBookingType"];
		}
		set
		{
			base.ObjectData.Properties["DefaultBookingType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "DefaultBookingType", value));
			}
		}
	}

	[Remote]
	public string Email
	{
		get
		{
			CheckUninitializedProperty("Email");
			return (string)base.ObjectData.Properties["Email"];
		}
		set
		{
			base.ObjectData.Properties["Email"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Email", value));
			}
		}
	}

	[Remote]
	public string Group
	{
		get
		{
			CheckUninitializedProperty("Group");
			return (string)base.ObjectData.Properties["Group"];
		}
		set
		{
			base.ObjectData.Properties["Group"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Group", value));
			}
		}
	}

	[Remote]
	public string Initials
	{
		get
		{
			CheckUninitializedProperty("Initials");
			return (string)base.ObjectData.Properties["Initials"];
		}
		set
		{
			base.ObjectData.Properties["Initials"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Initials", value));
			}
		}
	}

	[Remote]
	public string MaterialLabel
	{
		get
		{
			CheckUninitializedProperty("MaterialLabel");
			return (string)base.ObjectData.Properties["MaterialLabel"];
		}
		set
		{
			base.ObjectData.Properties["MaterialLabel"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MaterialLabel", value));
			}
		}
	}

	[Remote]
	public double MaximumCapacity
	{
		get
		{
			CheckUninitializedProperty("MaximumCapacity");
			return (double)base.ObjectData.Properties["MaximumCapacity"];
		}
		set
		{
			base.ObjectData.Properties["MaximumCapacity"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "MaximumCapacity", value));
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

	[Remote]
	public double OvertimeRate
	{
		get
		{
			CheckUninitializedProperty("OvertimeRate");
			return (double)base.ObjectData.Properties["OvertimeRate"];
		}
		set
		{
			base.ObjectData.Properties["OvertimeRate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OvertimeRate", value));
			}
		}
	}

	[Remote]
	public OvertimeRateFormat OvertimeRateUnits
	{
		get
		{
			CheckUninitializedProperty("OvertimeRateUnits");
			return (OvertimeRateFormat)base.ObjectData.Properties["OvertimeRateUnits"];
		}
		set
		{
			base.ObjectData.Properties["OvertimeRateUnits"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "OvertimeRateUnits", value));
			}
		}
	}

	[Remote]
	public string Phonetics
	{
		get
		{
			CheckUninitializedProperty("Phonetics");
			return (string)base.ObjectData.Properties["Phonetics"];
		}
		set
		{
			base.ObjectData.Properties["Phonetics"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "Phonetics", value));
			}
		}
	}

	[Remote]
	public double StandardRate
	{
		get
		{
			CheckUninitializedProperty("StandardRate");
			return (double)base.ObjectData.Properties["StandardRate"];
		}
		set
		{
			base.ObjectData.Properties["StandardRate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StandardRate", value));
			}
		}
	}

	[Remote]
	public StandardRateFormat StandardRateUnits
	{
		get
		{
			CheckUninitializedProperty("StandardRateUnits");
			return (StandardRateFormat)base.ObjectData.Properties["StandardRateUnits"];
		}
		set
		{
			base.ObjectData.Properties["StandardRateUnits"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "StandardRateUnits", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public DraftProjectResource(ClientRuntimeContext context, ObjectPath objectPath)
		: base(context, objectPath)
	{
	}

	protected override void InitNonPropertyFieldFromJson(string peekedName, JsonReader reader)
	{
		KeyValuePair<string, object> keyValuePair = reader.ReadKeyValue();
		FieldValues[keyValuePair.Key] = keyValuePair.Value;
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
		case "Assignments":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Assignments", Assignments, reader);
			Assignments.FromJson(reader);
			break;
		case "CanLevel":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CanLevel"] = reader.ReadBoolean();
			break;
		case "Code":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Code"] = reader.ReadString();
			break;
		case "CostAccrual":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CostAccrual"] = reader.ReadEnum<AccrueAt>();
			break;
		case "CostCenter":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CostCenter"] = reader.ReadString();
			break;
		case "CostPerUse":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CostPerUse"] = reader.ReadDouble();
			break;
		case "DefaultAssignmentOwner":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("DefaultAssignmentOwner", DefaultAssignmentOwner, reader);
			DefaultAssignmentOwner.FromJson(reader);
			break;
		case "DefaultBookingType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["DefaultBookingType"] = reader.ReadEnum<BookingType>();
			break;
		case "Email":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Email"] = reader.ReadString();
			break;
		case "Group":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Group"] = reader.ReadString();
			break;
		case "Initials":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Initials"] = reader.ReadString();
			break;
		case "MaterialLabel":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MaterialLabel"] = reader.ReadString();
			break;
		case "MaximumCapacity":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MaximumCapacity"] = reader.ReadDouble();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "OvertimeRate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OvertimeRate"] = reader.ReadDouble();
			break;
		case "OvertimeRateUnits":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["OvertimeRateUnits"] = reader.ReadEnum<OvertimeRateFormat>();
			break;
		case "Phonetics":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Phonetics"] = reader.ReadString();
			break;
		case "StandardRate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StandardRate"] = reader.ReadDouble();
			break;
		case "StandardRateUnits":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["StandardRateUnits"] = reader.ReadEnum<StandardRateFormat>();
			break;
		}
		return flag;
	}

	[PseudoRemote]
	internal object GetFieldValue(string fieldName)
	{
		object value = null;
		if (FieldValues.TryGetValue(fieldName, out value))
		{
			return value;
		}
		throw new PropertyOrFieldNotInitializedException();
	}

	public override void RefreshLoad()
	{
		base.RefreshLoad();
		LoadExpandoFields();
	}

	protected override void LoadExpandoFields()
	{
		foreach (string key in FieldValues.Keys)
		{
			Retrieve(key);
		}
	}

	[Remote]
	internal void SetCustomFieldValue(string fieldName, object value)
	{
		ClientRuntimeContext context = base.Context;
		FieldValues[fieldName] = value;
		ClientAction query = new ClientActionInvokeMethod(this, "SetCustomFieldValue", new object[2] { fieldName, value });
		context?.AddQuery(query);
	}

	[Remote]
	public void DeleteObject()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "DeleteObject", null);
		context.AddQuery(query);
		RemoveFromParentCollection();
	}
}
