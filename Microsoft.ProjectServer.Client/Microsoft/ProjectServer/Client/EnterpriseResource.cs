using System;
using System.Collections.Generic;
using System.ComponentModel;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.EnterpriseResource", ServerTypeId = "{f6167b82-e04e-4ce2-8631-09ce14f6277e}")]
public class EnterpriseResource : ClientObject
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
	public StatusAssignmentCollection Assignments
	{
		get
		{
			StatusAssignmentCollection statusAssignmentCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("Assignments", out var value))
			{
				statusAssignmentCollection = (StatusAssignmentCollection)value;
			}
			else
			{
				statusAssignmentCollection = new StatusAssignmentCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "Assignments"));
				base.ObjectData.ClientObjectProperties["Assignments"] = statusAssignmentCollection;
			}
			return statusAssignmentCollection;
		}
	}

	[Remote]
	public Calendar BaseCalendar
	{
		get
		{
			Calendar calendar;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("BaseCalendar", out var value))
			{
				calendar = (Calendar)value;
			}
			else
			{
				calendar = new Calendar(base.Context, new ObjectPathProperty(base.Context, base.Path, "BaseCalendar"));
				base.ObjectData.ClientObjectProperties["BaseCalendar"] = calendar;
			}
			return calendar;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["BaseCalendar"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "BaseCalendar", value));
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
	public DateTime Created
	{
		get
		{
			CheckUninitializedProperty("Created");
			return (DateTime)base.ObjectData.Properties["Created"];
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
	public string ExternalId
	{
		get
		{
			CheckUninitializedProperty("ExternalId");
			return (string)base.ObjectData.Properties["ExternalId"];
		}
		set
		{
			base.ObjectData.Properties["ExternalId"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "ExternalId", value));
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
	public DateTime HireDate
	{
		get
		{
			CheckUninitializedProperty("HireDate");
			return (DateTime)base.ObjectData.Properties["HireDate"];
		}
		set
		{
			base.ObjectData.Properties["HireDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "HireDate", value));
			}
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
	public bool IsActive
	{
		get
		{
			CheckUninitializedProperty("IsActive");
			return (bool)base.ObjectData.Properties["IsActive"];
		}
		set
		{
			base.ObjectData.Properties["IsActive"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "IsActive", value));
			}
		}
	}

	[Remote]
	public bool IsBudget
	{
		get
		{
			CheckUninitializedProperty("IsBudget");
			return (bool)base.ObjectData.Properties["IsBudget"];
		}
	}

	[Remote]
	public bool IsCheckedOut
	{
		get
		{
			CheckUninitializedProperty("IsCheckedOut");
			return (bool)base.ObjectData.Properties["IsCheckedOut"];
		}
	}

	[Remote]
	public bool IsGeneric
	{
		get
		{
			CheckUninitializedProperty("IsGeneric");
			return (bool)base.ObjectData.Properties["IsGeneric"];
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
	public DateTime Modified
	{
		get
		{
			CheckUninitializedProperty("Modified");
			return (DateTime)base.ObjectData.Properties["Modified"];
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
	public CalendarExceptionCollection ResourceCalendarExceptions
	{
		get
		{
			CalendarExceptionCollection calendarExceptionCollection;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("ResourceCalendarExceptions", out var value))
			{
				calendarExceptionCollection = (CalendarExceptionCollection)value;
			}
			else
			{
				calendarExceptionCollection = new CalendarExceptionCollection(base.Context, new ObjectPathProperty(base.Context, base.Path, "ResourceCalendarExceptions"));
				base.ObjectData.ClientObjectProperties["ResourceCalendarExceptions"] = calendarExceptionCollection;
			}
			return calendarExceptionCollection;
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
		set
		{
			base.ObjectData.Properties["TerminationDate"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TerminationDate", value));
			}
		}
	}

	[Remote]
	public User TimesheetManager
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("TimesheetManager", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "TimesheetManager"));
				base.ObjectData.ClientObjectProperties["TimesheetManager"] = user;
			}
			return user;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["TimesheetManager"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "TimesheetManager", value));
			}
		}
	}

	[Remote]
	public User User
	{
		get
		{
			User user;
			if (base.ObjectData.ClientObjectProperties.TryGetValue("User", out var value))
			{
				user = (User)value;
			}
			else
			{
				user = new User(base.Context, new ObjectPathProperty(base.Context, base.Path, "User"));
				base.ObjectData.ClientObjectProperties["User"] = user;
			}
			return user;
		}
		set
		{
			base.ObjectData.ClientObjectProperties["User"] = value;
			if (base.Context != null)
			{
				base.Context.AddQuery(new ClientActionSetProperty(this, "User", value));
			}
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public EnterpriseResource(ClientRuntimeContext context, ObjectPath objectPath)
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
		case "BaseCalendar":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("BaseCalendar", BaseCalendar, reader);
			BaseCalendar.FromJson(reader);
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
		case "Created":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Created"] = reader.ReadDateTime();
			break;
		case "CustomFields":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("CustomFields", CustomFields, reader);
			CustomFields.FromJson(reader);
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
		case "ExternalId":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["ExternalId"] = reader.ReadString();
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
		case "Initials":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Initials"] = reader.ReadString();
			break;
		case "IsActive":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsActive"] = reader.ReadBoolean();
			break;
		case "IsBudget":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsBudget"] = reader.ReadBoolean();
			break;
		case "IsCheckedOut":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsCheckedOut"] = reader.ReadBoolean();
			break;
		case "IsGeneric":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsGeneric"] = reader.ReadBoolean();
			break;
		case "IsTeam":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["IsTeam"] = reader.ReadBoolean();
			break;
		case "MaterialLabel":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["MaterialLabel"] = reader.ReadString();
			break;
		case "Modified":
			flag = true;
			reader.ReadName();
			base.ObjectData.Properties["Modified"] = reader.ReadDateTime();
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
		case "ResourceCalendarExceptions":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("ResourceCalendarExceptions", ResourceCalendarExceptions, reader);
			ResourceCalendarExceptions.FromJson(reader);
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
		case "TimesheetManager":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("TimesheetManager", TimesheetManager, reader);
			TimesheetManager.FromJson(reader);
			break;
		case "User":
			flag = true;
			reader.ReadName();
			UpdateClientObjectPropertyType("User", User, reader);
			User.FromJson(reader);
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

	[Remote]
	public void ForceCheckIn()
	{
		ClientRuntimeContext context = base.Context;
		ClientAction query = new ClientActionInvokeMethod(this, "ForceCheckIn", null);
		context.AddQuery(query);
	}

	[Remote]
	public static EnterpriseResource GetSelf(ClientRuntimeContext Context)
	{
		object value = null;
		if (!Context.StaticObjects.TryGetValue("Microsoft$ProjectServer$EnterpriseResource$Self", out value))
		{
			value = new EnterpriseResource(Context, new ObjectPathStaticProperty(Context, "{f6167b82-e04e-4ce2-8631-09ce14f6277e}", "Self"));
			Context.StaticObjects["Microsoft$ProjectServer$EnterpriseResource$Self"] = value;
		}
		return (EnterpriseResource)value;
	}
}
