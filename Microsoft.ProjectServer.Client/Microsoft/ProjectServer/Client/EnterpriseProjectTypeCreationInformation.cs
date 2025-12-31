using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;

namespace Microsoft.ProjectServer.Client;

[ScriptType("PS.EnterpriseProjectTypeCreationInformation", ValueObject = true, ServerTypeId = "{a6ab19cb-851d-4daf-b22c-dcbd221860bf}")]
public class EnterpriseProjectTypeCreationInformation : ClientValueObject
{
	private string m_description;

	private Guid m_id;

	private string m_imageUrl;

	private bool m_isDefault;

	private bool m_isManaged;

	private string m_name;

	private int m_order;

	private IEnumerable<ProjectDetailPageCreationInformation> m_projectDetailPages;

	private Guid m_projectPlanTemplateId;

	private Guid m_workflowAssociationId;

	private string m_workflowAssociationName;

	private string m_workspaceTemplateName;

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
	public string ImageUrl
	{
		get
		{
			return m_imageUrl;
		}
		set
		{
			m_imageUrl = value;
		}
	}

	[Remote]
	public bool IsDefault
	{
		get
		{
			return m_isDefault;
		}
		set
		{
			m_isDefault = value;
		}
	}

	[Remote]
	public bool IsManaged
	{
		get
		{
			return m_isManaged;
		}
		set
		{
			m_isManaged = value;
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
	public int Order
	{
		get
		{
			return m_order;
		}
		set
		{
			m_order = value;
		}
	}

	[Remote]
	public IEnumerable<ProjectDetailPageCreationInformation> ProjectDetailPages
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
	public Guid ProjectPlanTemplateId
	{
		get
		{
			return m_projectPlanTemplateId;
		}
		set
		{
			m_projectPlanTemplateId = value;
		}
	}

	[Remote]
	public Guid WorkflowAssociationId
	{
		get
		{
			return m_workflowAssociationId;
		}
		set
		{
			m_workflowAssociationId = value;
		}
	}

	[Remote]
	public string WorkflowAssociationName
	{
		get
		{
			return m_workflowAssociationName;
		}
		set
		{
			m_workflowAssociationName = value;
		}
	}

	[Remote]
	public string WorkspaceTemplateName
	{
		get
		{
			return m_workspaceTemplateName;
		}
		set
		{
			m_workspaceTemplateName = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{a6ab19cb-851d-4daf-b22c-dcbd221860bf}";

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
		writer.WriteAttributeString("Name", "Description");
		DataConvert.WriteValueToXmlElement(writer, Description, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Id");
		DataConvert.WriteValueToXmlElement(writer, Id, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ImageUrl");
		DataConvert.WriteValueToXmlElement(writer, ImageUrl, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsDefault");
		DataConvert.WriteValueToXmlElement(writer, IsDefault, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "IsManaged");
		DataConvert.WriteValueToXmlElement(writer, IsManaged, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Name");
		DataConvert.WriteValueToXmlElement(writer, Name, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Order");
		DataConvert.WriteValueToXmlElement(writer, Order, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ProjectDetailPages");
		DataConvert.WriteValueToXmlElement(writer, ProjectDetailPages, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ProjectPlanTemplateId");
		DataConvert.WriteValueToXmlElement(writer, ProjectPlanTemplateId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "WorkflowAssociationId");
		DataConvert.WriteValueToXmlElement(writer, WorkflowAssociationId, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "WorkflowAssociationName");
		DataConvert.WriteValueToXmlElement(writer, WorkflowAssociationName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "WorkspaceTemplateName");
		DataConvert.WriteValueToXmlElement(writer, WorkspaceTemplateName, serializationContext);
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
		case "ImageUrl":
			flag = true;
			reader.ReadName();
			m_imageUrl = reader.ReadString();
			break;
		case "IsDefault":
			flag = true;
			reader.ReadName();
			m_isDefault = reader.ReadBoolean();
			break;
		case "IsManaged":
			flag = true;
			reader.ReadName();
			m_isManaged = reader.ReadBoolean();
			break;
		case "Name":
			flag = true;
			reader.ReadName();
			m_name = reader.ReadString();
			break;
		case "Order":
			flag = true;
			reader.ReadName();
			m_order = reader.ReadInt32();
			break;
		case "ProjectDetailPages":
			flag = true;
			reader.ReadName();
			m_projectDetailPages = reader.ReadList<ProjectDetailPageCreationInformation>();
			break;
		case "ProjectPlanTemplateId":
			flag = true;
			reader.ReadName();
			m_projectPlanTemplateId = reader.ReadGuid();
			break;
		case "WorkflowAssociationId":
			flag = true;
			reader.ReadName();
			m_workflowAssociationId = reader.ReadGuid();
			break;
		case "WorkflowAssociationName":
			flag = true;
			reader.ReadName();
			m_workflowAssociationName = reader.ReadString();
			break;
		case "WorkspaceTemplateName":
			flag = true;
			reader.ReadName();
			m_workspaceTemplateName = reader.ReadString();
			break;
		}
		return flag;
	}
}
