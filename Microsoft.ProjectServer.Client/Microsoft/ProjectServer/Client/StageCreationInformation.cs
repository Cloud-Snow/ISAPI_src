using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.StageCreationInformation", ValueObject = true, ServerTypeId = "{9f32eaa1-0131-41fe-bf60-7063fdd7c288}")]
public class StageCreationInformation : ClientValueObject
{
	private StrategicImpactBehavior m_behavior;

	private bool m_checkInRequired;

	private IEnumerable<StageCustomFieldCreationInformation> m_customFields;

	private string m_description;

	private Guid m_id;

	private string m_name;

	private Guid m_phaseId;

	private IEnumerable<StageDetailPageCreationInformation> m_projectDetailPages;

	private string m_submitDescription;

	private Guid m_workflowStatusPageId;

	[Remote]
	public StrategicImpactBehavior Behavior
	{
		get
		{
			return m_behavior;
		}
		set
		{
			m_behavior = value;
		}
	}

	[Remote]
	public bool CheckInRequired
	{
		get
		{
			return m_checkInRequired;
		}
		set
		{
			m_checkInRequired = value;
		}
	}

	[Remote]
	public IEnumerable<StageCustomFieldCreationInformation> CustomFields
	{
		get
		{
			return m_customFields;
		}
		set
		{
			m_customFields = value;
		}
	}

	[Remote]
	public string Description
	{
		get
		{
			return m_description;
		}
		set
		{
			m_description = value;
		}
	}

	[Remote]
	public Guid Id
	{
		get
		{
			return m_id;
		}
		set
		{
			m_id = value;
		}
	}

	[Remote]
	public string Name
	{
		get
		{
			return m_name;
		}
		set
		{
			m_name = value;
		}
	}

	[Remote]
	public Guid PhaseId
	{
		get
		{
			return m_phaseId;
		}
		set
		{
			m_phaseId = value;
		}
	}

	[Remote]
	public IEnumerable<StageDetailPageCreationInformation> ProjectDetailPages
	{
		get
		{
			return m_projectDetailPages;
		}
		set
		{
			m_projectDetailPages = value;
		}
	}

	[Remote]
	public string SubmitDescription
	{
		get
		{
			return m_submitDescription;
		}
		set
		{
			m_submitDescription = value;
		}
	}

	[Remote]
	public Guid WorkflowStatusPageId
	{
		get
		{
			return m_workflowStatusPageId;
		}
		set
		{
			m_workflowStatusPageId = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{9f32eaa1-0131-41fe-bf60-7063fdd7c288}";

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		if (serializationContext == null)
		{
			throw new ArgumentNullException("serializationContext");
		}
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Behavior");
		DataConvert.WriteValueToXmlElement(writer, Behavior, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CheckInRequired");
		DataConvert.WriteValueToXmlElement(writer, CheckInRequired, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "CustomFields");
		DataConvert.WriteValueToXmlElement(writer, CustomFields, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Description");
		DataConvert.WriteValueToXmlElement(writer, Description, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PhaseId");
		DataConvert.WriteValueToXmlElement(writer, PhaseId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ProjectDetailPages");
		DataConvert.WriteValueToXmlElement(writer, ProjectDetailPages, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SubmitDescription");
		DataConvert.WriteValueToXmlElement(writer, SubmitDescription, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "WorkflowStatusPageId");
		DataConvert.WriteValueToXmlElement(writer, WorkflowStatusPageId, serializationContext);
		writer.WriteEndElement();
		base.WriteToXml(writer, serializationContext);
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
		case "Behavior":
			flag = true;
			reader.ReadName();
			m_behavior = reader.ReadEnum<StrategicImpactBehavior>();
			break;
		case "CheckInRequired":
			flag = true;
			reader.ReadName();
			m_checkInRequired = reader.ReadBoolean();
			break;
		case "CustomFields":
			flag = true;
			reader.ReadName();
			m_customFields = reader.ReadList<StageCustomFieldCreationInformation>();
			break;
		case "Description":
			flag = true;
			reader.ReadName();
			m_description = reader.ReadString();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadGuid();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "PhaseId":
			flag = true;
			reader.ReadName();
			m_phaseId = reader.ReadGuid();
			break;
		case "ProjectDetailPages":
			flag = true;
			reader.ReadName();
			m_projectDetailPages = reader.ReadList<StageDetailPageCreationInformation>();
			break;
		case "SubmitDescription":
			flag = true;
			reader.ReadName();
			m_submitDescription = reader.ReadString();
			break;
		case "WorkflowStatusPageId":
			flag = true;
			reader.ReadName();
			m_workflowStatusPageId = reader.ReadGuid();
			break;
		}
		return flag;
	}

	public StageCreationInformation()
	{
	}
}
