using System;
using System.Collections;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Workflow;

/// <summary>Represents the properties of a workflow task.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableExcludeInterface(SubsetCallableExcludeMemberType.UnsupportedExternalType, ExcludeInterface = typeof(ISerializable))]
[SubsetCallableType]
public class SPWorkflowTaskProperties : SPAutoSerializingObject, ISerializable
{
	[Persisted]
	private Hashtable m_ExtendedProperties = new Hashtable();

	/// <summary>Gets or sets the ID of the workflow task type in the workflow instance.</summary>
	/// <returns>An Integer that represents the task type ID.</returns>
	public int TaskType
	{
		get
		{
			if (!ExtendedProperties.ContainsKey(SPBuiltInFieldId.TaskType) || ExtendedProperties[SPBuiltInFieldId.TaskType] == null)
			{
				return 0;
			}
			if (ExtendedProperties[SPBuiltInFieldId.TaskType] is string)
			{
				return int.Parse((string)ExtendedProperties[SPBuiltInFieldId.TaskType], CultureInfo.InvariantCulture);
			}
			return (int)ExtendedProperties[SPBuiltInFieldId.TaskType];
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.TaskType] = value;
		}
	}

	/// <summary>Get or sets the date and time when the task starts.</summary>
	/// <returns>A DateTime that represents when the task starts.</returns>
	public DateTime StartDate
	{
		get
		{
			return GetDateFromProperties(ExtendedProperties, SPBuiltInFieldId.StartDate);
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.StartDate] = value;
		}
	}

	/// <summary>Gets or sets the date and time when the workflow task is due.</summary>
	/// <returns>A DateTime that represents when the task is due.</returns>
	public DateTime DueDate
	{
		get
		{
			return GetDateFromProperties(ExtendedProperties, SPBuiltInFieldId.TaskDueDate);
		}
		set
		{
			if (value != DateTime.MinValue)
			{
				ExtendedProperties[SPBuiltInFieldId.TaskDueDate] = value;
			}
		}
	}

	/// <summary>Gets or sets the user name of the person to whom the workflow task is assigned.</summary>
	/// <returns>A String that represents the user name.</returns>
	public string AssignedTo
	{
		get
		{
			return (string)ExtendedProperties[SPBuiltInFieldId.AssignedTo];
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.AssignedTo] = value;
		}
	}

	/// <summary>Gets or sets the description of the workflow task.</summary>
	/// <returns>A String that represents the task description.</returns>
	public string Description
	{
		get
		{
			return (string)ExtendedProperties[SPBuiltInFieldId.Body];
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.Body] = value;
		}
	}

	/// <summary>Gets or sets the title of the workflow task.</summary>
	/// <returns>A String that represents the task title.</returns>
	public string Title
	{
		get
		{
			return (string)ExtendedProperties[SPBuiltInFieldId.Title];
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.Title] = value;
		}
	}

	public string OnBehalfEmail
	{
		get
		{
			return (string)ExtendedProperties[SPBuiltInFieldId.OffsiteParticipant];
		}
		set
		{
			if (value != null && value.Length > 255)
			{
				throw new ArgumentException();
			}
			ExtendedProperties[SPBuiltInFieldId.OffsiteParticipant] = value;
		}
	}

	public string OnBehalfReason
	{
		get
		{
			return (string)ExtendedProperties[SPBuiltInFieldId.OffsiteParticipantReason];
		}
		set
		{
			if (value != null && value.Length > 255)
			{
				throw new ArgumentException();
			}
			ExtendedProperties[SPBuiltInFieldId.OffsiteParticipantReason] = value;
		}
	}

	public bool SendEmailNotification
	{
		get
		{
			if (ExtendedProperties[SPBuiltInFieldId.SendEmailNotification] == null)
			{
				return true;
			}
			return (bool)ExtendedProperties[SPBuiltInFieldId.SendEmailNotification];
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.SendEmailNotification] = value;
		}
	}

	public string EmailBody
	{
		get
		{
			return (string)ExtendedProperties[SPBuiltInFieldId.EmailBody];
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.EmailBody] = value;
		}
	}

	/// <summary>Gets or sets whether the task has a custom e-mail body text. True if the task has a custom e-mail body.</summary>
	/// <returns>A Boolean that represents whether the task has a custom e-mail body text.</returns>
	public bool HasCustomEmailBody
	{
		get
		{
			if (ExtendedProperties[SPBuiltInFieldId.HasCustomEmailBody] == null)
			{
				return false;
			}
			return (bool)ExtendedProperties[SPBuiltInFieldId.HasCustomEmailBody];
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.HasCustomEmailBody] = value;
		}
	}

	/// <summary>Gets or set the percentage of the task that is complete.</summary>
	public float PercentComplete
	{
		get
		{
			if (ExtendedProperties[SPBuiltInFieldId.PercentComplete] == null)
			{
				return 0f;
			}
			if (ExtendedProperties[SPBuiltInFieldId.PercentComplete] is string)
			{
				return float.Parse((string)ExtendedProperties[SPBuiltInFieldId.PercentComplete], CultureInfo.InvariantCulture);
			}
			return (float)ExtendedProperties[SPBuiltInFieldId.PercentComplete];
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.PercentComplete] = value;
		}
	}

	/// <summary>Gets or sets the ID of the workflow task.</summary>
	/// <returns>An Integer that represents the task ID.</returns>
	public int TaskItemId
	{
		get
		{
			if (ExtendedProperties[SPBuiltInFieldId.ID] == null)
			{
				return -1;
			}
			return (int)ExtendedProperties[SPBuiltInFieldId.ID];
		}
		set
		{
			ExtendedProperties[SPBuiltInFieldId.ID] = value;
		}
	}

	/// <summary>Gets a hash table that represents the collection of extended task properties as name-value pairs.</summary>
	/// <returns>A HashTable that represents the extended task properties.</returns>
	public Hashtable ExtendedProperties => m_ExtendedProperties;

	public SPWorkflowTaskProperties()
	{
		Initialize(null, null);
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	protected SPWorkflowTaskProperties(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SecurityPermission(SecurityAction.Demand, Flags = SecurityPermissionFlag.SerializationFormatter)]
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedExternalType)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
	}

	private void SetExtendedProperty(SPListItem task, string key, object value)
	{
		SPField sPField = task?.Fields.GetField(key, bThrowException: false);
		if (task != null && sPField != null)
		{
			if (sPField.FieldValueType == typeof(DateTime) && value is string && string.IsNullOrEmpty((string)value))
			{
				value = null;
			}
			else if (sPField.Type == SPFieldType.User)
			{
				if (sPField.FieldValueType == typeof(SPFieldUserValueCollection) && value != null)
				{
					value = value.ToString();
				}
				SPFieldUserValue sPFieldUserValue = new SPFieldUserValue(task.Web, value.ToString());
				if (sPFieldUserValue.User != null)
				{
					value = sPFieldUserValue.User.LoginName;
				}
				else if (sPFieldUserValue.LookupId != 0)
				{
					try
					{
						value = task.Web.SiteGroups.GetByID(sPFieldUserValue.LookupId).Name;
					}
					catch (SPException)
					{
					}
				}
			}
			ExtendedProperties[sPField.Id] = value;
		}
		else
		{
			ExtendedProperties[key] = value;
		}
	}

	internal SPWorkflowTaskProperties(SPListItem task, SPItemEventDataCollection eventprops, XmlDocument xdExtraProps)
	{
		m_ExtendedProperties = new Hashtable();
		foreach (object key in eventprops.Properties.Keys)
		{
			if (key is string)
			{
				SetExtendedProperty(task, (string)key, eventprops.Properties[key]);
			}
			else if (key is Guid)
			{
				ExtendedProperties[key] = eventprops.Properties[key];
			}
		}
		if (eventprops["ID"] != null)
		{
			ExtendedProperties[SPBuiltInFieldId.ID] = eventprops["ID"];
		}
		foreach (object key2 in eventprops.ChangedProperties.Keys)
		{
			if (key2 is string)
			{
				SetExtendedProperty(task, (string)key2, eventprops.ChangedProperties[key2]);
			}
			else if (key2 is Guid)
			{
				ExtendedProperties[key2] = eventprops.Properties[key2];
			}
		}
		Initialize(task, xdExtraProps);
	}

	private void Initialize(SPListItem task, XmlDocument xd)
	{
		if (xd == null || xd.FirstChild == null)
		{
			return;
		}
		XmlNode firstChild = xd.FirstChild;
		foreach (XmlAttribute attribute in firstChild.Attributes)
		{
			string key = attribute.LocalName.Substring(4);
			SetExtendedProperty(task, key, attribute.Value);
		}
	}

	private static DateTime GetDateFromProperties(Hashtable props, object key)
	{
		DateTime result = DateTime.MinValue;
		if (props.ContainsKey(key))
		{
			object obj = props[key];
			if (obj is DateTime)
			{
				result = (DateTime)obj;
			}
			else
			{
				string text = (string)obj;
				if (!string.IsNullOrEmpty(text))
				{
					result = DateTime.Parse(text, CultureInfo.InvariantCulture);
				}
			}
		}
		return result;
	}
}
