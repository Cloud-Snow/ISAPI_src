using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.PublishedProjectResource", ServerTypeId = "{4fb6a0cf-2675-4a37-a25c-265703bb77a5}")]
public class PublishedProjectResource : ProjectResource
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
	}

	[Remote]
	public PublishedAssignmentCollection Assignments
	{
		get
		{
			PublishedAssignmentCollection publishedAssignmentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Assignments", out var value))
			{
				publishedAssignmentCollection = (PublishedAssignmentCollection)value;
			}
			else
			{
				publishedAssignmentCollection = new PublishedAssignmentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Assignments"));
				base.ObjectData.ClientObjectProperties["Assignments"] = publishedAssignmentCollection;
			}
			return publishedAssignmentCollection;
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
	}

	[Remote]
	public string Code
	{
		get
		{
			CheckUninitializedProperty("Code");
			return (string)base.ObjectData.Properties["Code"];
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
	}

	[Remote]
	public string CostCenter
	{
		get
		{
			CheckUninitializedProperty("CostCenter");
			return (string)base.ObjectData.Properties["CostCenter"];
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
	}

	[Remote]
	public BookingType DefaultBookingType
	{
		get
		{
			CheckUninitializedProperty("DefaultBookingType");
			return (BookingType)base.ObjectData.Properties["DefaultBookingType"];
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
	}

	[Remote]
	public string Group
	{
		get
		{
			CheckUninitializedProperty("Group");
			return (string)base.ObjectData.Properties["Group"];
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
	}

	[Remote]
	public string MaterialLabel
	{
		get
		{
			CheckUninitializedProperty("MaterialLabel");
			return (string)base.ObjectData.Properties["MaterialLabel"];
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
	}

	[Remote]
	public string Name
	{
		get
		{
			CheckUninitializedProperty("Name");
			return (string)base.ObjectData.Properties["Name"];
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
	}

	[Remote]
	public OvertimeRateFormat OvertimeRateUnits
	{
		get
		{
			CheckUninitializedProperty("OvertimeRateUnits");
			return (OvertimeRateFormat)base.ObjectData.Properties["OvertimeRateUnits"];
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
	}

	[Remote]
	public double StandardRate
	{
		get
		{
			CheckUninitializedProperty("StandardRate");
			return (double)base.ObjectData.Properties["StandardRate"];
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
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PublishedProjectResource(ClientRuntimeContext context, ObjectPath objectPath)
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
}
