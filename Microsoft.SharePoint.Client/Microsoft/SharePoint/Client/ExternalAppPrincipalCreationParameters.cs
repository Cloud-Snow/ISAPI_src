using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client;

[ScriptType("SP.ExternalAppPrincipalCreationParameters", ValueObject = true, ServerTypeId = "{5d3a2eae-4870-414e-b9ae-8f1904b28408}")]
public sealed class ExternalAppPrincipalCreationParameters : ClientValueObject
{
	private string m_appIdentifier;

	private IList<string> m_applicationEndpointAuthorities;

	private AppPrincipalCredential m_credential;

	private string m_displayName;

	private IList<string> m_redirectAddresses;

	private bool m_trustedForDelegation;

	[Remote]
	public string AppIdentifier
	{
		get
		{
			return m_appIdentifier;
		}
		set
		{
			m_appIdentifier = value;
		}
	}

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
	public AppPrincipalCredential Credential
	{
		get
		{
			return m_credential;
		}
		set
		{
			m_credential = value;
		}
	}

	[Remote]
	public string DisplayName
	{
		get
		{
			return m_displayName;
		}
		set
		{
			m_displayName = value;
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

	[Remote]
	public bool TrustedForDelegation
	{
		get
		{
			return m_trustedForDelegation;
		}
		set
		{
			m_trustedForDelegation = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{5d3a2eae-4870-414e-b9ae-8f1904b28408}";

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
		writer.WriteAttributeString("Name", "AppIdentifier");
		DataConvert.WriteValueToXmlElement(writer, AppIdentifier, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ApplicationEndpointAuthorities");
		DataConvert.WriteValueToXmlElement(writer, ApplicationEndpointAuthorities, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Credential");
		DataConvert.WriteValueToXmlElement(writer, Credential, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "DisplayName");
		DataConvert.WriteValueToXmlElement(writer, DisplayName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "RedirectAddresses");
		DataConvert.WriteValueToXmlElement(writer, RedirectAddresses, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "TrustedForDelegation");
		DataConvert.WriteValueToXmlElement(writer, TrustedForDelegation, serializationContext);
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
		case "AppIdentifier":
			flag = true;
			reader.ReadName();
			m_appIdentifier = reader.ReadString();
			break;
		case "ApplicationEndpointAuthorities":
			flag = true;
			reader.ReadName();
			m_applicationEndpointAuthorities = reader.ReadList<string>();
			break;
		case "DisplayName":
			flag = true;
			reader.ReadName();
			m_displayName = reader.ReadString();
			break;
		case "RedirectAddresses":
			flag = true;
			reader.ReadName();
			m_redirectAddresses = reader.ReadList<string>();
			break;
		case "TrustedForDelegation":
			flag = true;
			reader.ReadName();
			m_trustedForDelegation = reader.ReadBoolean();
			break;
		}
		return flag;
	}
}
