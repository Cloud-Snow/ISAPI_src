using System;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.TaskLinkCreationInformation", ValueObject = true, ServerTypeId = "{735b458f-32e6-4629-a7a5-ecc8451e2fe1}")]
public class TaskLinkCreationInformation : ClientValueObject
{
	private DependencyType m_dependencyType;

	private Guid m_endId;

	private Guid m_id;

	private Guid m_startId;

	[Remote]
	public DependencyType DependencyType
	{
		get
		{
			return m_dependencyType;
		}
		set
		{
			m_dependencyType = value;
		}
	}

	[Remote]
	public Guid EndId
	{
		get
		{
			return m_endId;
		}
		set
		{
			m_endId = value;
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
	public Guid StartId
	{
		get
		{
			return m_startId;
		}
		set
		{
			m_startId = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{735b458f-32e6-4629-a7a5-ecc8451e2fe1}";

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
		writer.WriteAttributeString("Name", "DependencyType");
		DataConvert.WriteValueToXmlElement(writer, DependencyType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "EndId");
		DataConvert.WriteValueToXmlElement(writer, EndId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "StartId");
		DataConvert.WriteValueToXmlElement(writer, StartId, serializationContext);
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
		case "DependencyType":
			flag = true;
			reader.ReadName();
			m_dependencyType = reader.ReadEnum<DependencyType>();
			break;
		case "EndId":
			flag = true;
			reader.ReadName();
			m_endId = reader.ReadGuid();
			break;
		case "Id":
			flag = true;
			reader.ReadName();
			m_id = reader.ReadGuid();
			break;
		case "StartId":
			flag = true;
			reader.ReadName();
			m_startId = reader.ReadGuid();
			break;
		}
		return flag;
	}

	public TaskLinkCreationInformation()
	{
	}
}
