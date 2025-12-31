using System;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

/// <summary>Contains the properties that can be set when creating an assignment.</summary>
[ScriptType("PS.AssignmentCreationInformation", ValueObject = true, ServerTypeId = "{f9c5fe6f-1a1b-4134-bc78-c145400f9b58}")]
public class AssignmentCreationInformation : ClientValueObject
{
	private DateTime m_finish;

	private Guid m_id;

	private string m_notes;

	private Guid m_resourceId;

	private DateTime m_start;

	private Guid m_taskId;

	/// <summary>Gets or sets the assignment finish date and time.</summary>
	/// <returns>The assignment finish date and time.</returns>
	[Remote]
	public DateTime Finish
	{
		get
		{
			return m_finish;
		}
		set
		{
			m_finish = value;
		}
	}

	/// <summary>Gets or sets the GUID of the assignment.</summary>
	/// <returns>The assignment GUID.</returns>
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

	/// <summary>Gets or sets the notes for the assignment.</summary>
	/// <returns>The text value of the assignment notes.</returns>
	[Remote]
	public string Notes
	{
		get
		{
			return m_notes;
		}
		set
		{
			m_notes = value;
		}
	}

	/// <summary>Gets or sets the GUID of the resource for the assignment.</summary>
	/// <returns>The GUID of the resource.</returns>
	[Remote]
	public Guid ResourceId
	{
		get
		{
			return m_resourceId;
		}
		set
		{
			m_resourceId = value;
		}
	}

	/// <summary>Gets or sets the assignment start date and time.</summary>
	/// <returns>The start date and time.</returns>
	[Remote]
	public DateTime Start
	{
		get
		{
			return m_start;
		}
		set
		{
			m_start = value;
		}
	}

	/// <summary>Gets or sets the GUID of the task for the assignment.</summary>
	/// <returns>The task GUID.</returns>
	[Remote]
	public Guid TaskId
	{
		get
		{
			return m_taskId;
		}
		set
		{
			m_taskId = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{f9c5fe6f-1a1b-4134-bc78-c145400f9b58}";

	/// <summary>Reserved for internal use.</summary>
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
		writer.WriteAttributeString("Name", "Finish");
		DataConvert.WriteValueToXmlElement(writer, Finish, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Notes");
		DataConvert.WriteValueToXmlElement(writer, Notes, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ResourceId");
		DataConvert.WriteValueToXmlElement(writer, ResourceId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Start");
		DataConvert.WriteValueToXmlElement(writer, Start, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TaskId");
		DataConvert.WriteValueToXmlElement(writer, TaskId, serializationContext);
		writer.WriteEndElement();
		base.WriteToXml(writer, serializationContext);
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="peekedName">The name of the property to initialize.</param>
	/// <param name="reader">The JsonReader object that initializes the property value from the JSON data.</param>
	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		switch (peekedName)
		{
		case "Finish":
			flag = true;
			reader.ReadName();
			m_finish = reader.ReadDateTime();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadGuid();
			break;
		case "Notes":
			flag = true;
			reader.ReadName();
			m_notes = reader.ReadString();
			break;
		case "ResourceId":
			flag = true;
			reader.ReadName();
			m_resourceId = reader.ReadGuid();
			break;
		case "Start":
			flag = true;
			reader.ReadName();
			m_start = reader.ReadDateTime();
			break;
		case "TaskId":
			flag = true;
			reader.ReadName();
			m_taskId = reader.ReadGuid();
			break;
		}
		return flag;
	}

	/// <summary>Creates an instance of the AssignmentCreationInformation class.</summary>
	public AssignmentCreationInformation()
	{
	}
}
