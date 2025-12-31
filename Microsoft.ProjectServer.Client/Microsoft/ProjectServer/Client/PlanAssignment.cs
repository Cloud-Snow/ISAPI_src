using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.PlanAssignment", ServerTypeId = "{f97903cb-3125-474c-bdad-03e77d26d0bd}")]
public class PlanAssignment : ClientObject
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
	public BookingType BookingType
	{
		get
		{
			CheckUninitializedProperty("BookingType");
			return (BookingType)base.ObjectData.Properties["BookingType"];
		}
		set
		{
			base.ObjectData.Properties["BookingType"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "BookingType", value));
			}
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
	public string CostCenter
	{
		get
		{
			CheckUninitializedProperty("CostCenter");
			return (string)base.ObjectData.Properties["CostCenter"];
		}
	}

	[Remote]
	public CustomFieldCollection CustomFields
	{
		get
		{
			CustomFieldCollection customFieldCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("CustomFields", out var value))
			{
				customFieldCollection = (CustomFieldCollection)value;
			}
			else
			{
				customFieldCollection = new CustomFieldCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "CustomFields"));
				base.ObjectData.ClientObjectProperties["CustomFields"] = customFieldCollection;
			}
			return customFieldCollection;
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
	public DateTime HireDate
	{
		get
		{
			CheckUninitializedProperty("HireDate");
			return (DateTime)base.ObjectData.Properties["HireDate"];
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			CheckUninitializedProperty("Id");
			return (Guid)base.ObjectData.Properties["Id"];
		}
	}

	[Remote]
	public PlanAssignmentIntervalCollection Intervals
	{
		get
		{
			PlanAssignmentIntervalCollection planAssignmentIntervalCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Intervals", out var value))
			{
				planAssignmentIntervalCollection = (PlanAssignmentIntervalCollection)value;
			}
			else
			{
				planAssignmentIntervalCollection = new PlanAssignmentIntervalCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Intervals"));
				base.ObjectData.ClientObjectProperties["Intervals"] = planAssignmentIntervalCollection;
			}
			return planAssignmentIntervalCollection;
		}
	}

	[Remote]
	public bool IsTeam
	{
		get
		{
			CheckUninitializedProperty("IsTeam");
			return (bool)base.ObjectData.Properties["IsTeam"];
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
	public string Phonetics
	{
		get
		{
			CheckUninitializedProperty("Phonetics");
			return (string)base.ObjectData.Properties["Phonetics"];
		}
	}

	[Remote]
	public EnterpriseResource Resource
	{
		get
		{
			EnterpriseResource enterpriseResource;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Resource", out var value))
			{
				enterpriseResource = (EnterpriseResource)value;
			}
			else
			{
				enterpriseResource = new EnterpriseResource(base.Context, new ObjectPathProperty(base.Context, base.Path, "Resource"));
				base.ObjectData.ClientObjectProperties["Resource"] = enterpriseResource;
			}
			return enterpriseResource;
		}
	}

	[Remote]
	public EnterpriseResourceType ResourceType
	{
		get
		{
			CheckUninitializedProperty("ResourceType");
			return (EnterpriseResourceType)base.ObjectData.Properties["ResourceType"];
		}
	}

	[Remote]
	public DateTime TerminationDate
	{
		get
		{
			CheckUninitializedProperty("TerminationDate");
			return (DateTime)base.ObjectData.Properties["TerminationDate"];
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public PlanAssignment(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "BookingType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["BookingType"] = reader.ReadEnum<BookingType>();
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
		case "CostCenter":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["CostCenter"] = reader.ReadString();
			break;
		case "CustomFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CustomFields", CustomFields, reader);
			CustomFields.FromJson(reader);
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
		case "HireDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["HireDate"] = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Id"] = reader.ReadGuid();
			break;
		case "Intervals":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Intervals", Intervals, reader);
			Intervals.FromJson(reader);
			break;
		case "IsTeam":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsTeam"] = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Name"] = reader.ReadString();
			break;
		case "Phonetics":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Phonetics"] = reader.ReadString();
			break;
		case "Resource":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("Resource", Resource, reader);
			Resource.FromJson(reader);
			break;
		case "ResourceType":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ResourceType"] = reader.ReadEnum<EnterpriseResourceType>();
			break;
		case "TerminationDate":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["TerminationDate"] = reader.ReadDateTime();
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
