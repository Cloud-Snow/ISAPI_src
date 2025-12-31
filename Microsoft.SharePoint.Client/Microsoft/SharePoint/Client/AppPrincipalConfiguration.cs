using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.AppPrincipalConfiguration", ValueObject = true, ServerTypeId = "{358f59ee-7e98-4cc0-9f40-a160ccf3879f}")]
public sealed class AppPrincipalConfiguration : ClientValueObject
{
	private IList<string> m_applicationEndpointAuthorities;

	private IList<string> m_applicationPrincipalNames;

	private string m_nameIdentifier;

	private IList<string> m_redirectAddresses;

	[Remote]
	public IList<string> ApplicationEndpointAuthorities
	{
		get
		{
			return m_applicationEndpointAuthorities;
		}
		set
		{
			m_applicationEndpointAuthorities = value;
		}
	}

	[Remote]
	public IList<string> ApplicationPrincipalNames
	{
		get
		{
			return m_applicationPrincipalNames;
		}
		set
		{
			m_applicationPrincipalNames = value;
		}
	}

	[Remote]
	public string NameIdentifier
	{
		get
		{
			return m_nameIdentifier;
		}
		set
		{
			m_nameIdentifier = value;
		}
	}

	[Remote]
	public IList<string> RedirectAddresses
	{
		get
		{
			return m_redirectAddresses;
		}
		set
		{
			m_redirectAddresses = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{358f59ee-7e98-4cc0-9f40-a160ccf3879f}";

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
		writer.WriteAttributeString("Name", "ApplicationEndpointAuthorities");
		DataConvert.WriteValueToXmlElement(writer, ApplicationEndpointAuthorities, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ApplicationPrincipalNames");
		DataConvert.WriteValueToXmlElement(writer, ApplicationPrincipalNames, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "NameIdentifier");
		DataConvert.WriteValueToXmlElement(writer, NameIdentifier, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RedirectAddresses");
		DataConvert.WriteValueToXmlElement(writer, RedirectAddresses, serializationContext);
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
		case "ApplicationEndpointAuthorities":
			flag = true;
			reader.ReadName();
			m_applicationEndpointAuthorities = reader.ReadList<string>();
			break;
		case "ApplicationPrincipalNames":
			flag = true;
			reader.ReadName();
			m_applicationPrincipalNames = reader.ReadList<string>();
			break;
		case "NameIdentifier":
			flag = true;
			reader.ReadName();
			m_nameIdentifier = reader.ReadString();
			break;
		case "RedirectAddresses":
			flag = true;
			reader.ReadName();
			m_redirectAddresses = reader.ReadList<string>();
			break;
		}
		return flag;
	}
}
