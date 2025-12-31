using System;
using System.ComponentModel;
using System.Xml;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Utilities;

namespace Microsoft.SharePoint.ApplicationPages.ClientPickerQuery;

[ScriptType("SP.UI.ApplicationPages.ClientPeoplePickerQueryParameters", ValueObject = true, ServerTypeId = "{ac9358c6-e9b1-4514-bf6e-106acbfb19ce}")]
public sealed class ClientPeoplePickerQueryParameters : ClientValueObject
{
	private bool m_allowEmailAddresses;

	private bool m_allowMultipleEntities;

	private bool m_allowOnlyEmailAddresses;

	private bool m_allUrlZones;

	private string m_enabledClaimProviders;

	private bool m_forceClaims;

	private int m_maximumEntitySuggestions;

	private PrincipalSource m_principalSource;

	private PrincipalType m_principalType;

	private string m_queryString;

	private bool m_required;

	private int m_sharePointGroupID;

	private UrlZone m_urlZone;

	private bool m_urlZoneSpecified;

	private Microsoft.SharePoint.Client.Web m_web;

	private Guid m_webApplicationID;

	[Remote]
	public bool AllowEmailAddresses
	{
		get
		{
			return m_allowEmailAddresses;
		}
		set
		{
			m_allowEmailAddresses = value;
		}
	}

	[Remote]
	public bool AllowMultipleEntities
	{
		get
		{
			return m_allowMultipleEntities;
		}
		set
		{
			m_allowMultipleEntities = value;
		}
	}

	[Remote]
	public bool AllowOnlyEmailAddresses
	{
		get
		{
			return m_allowOnlyEmailAddresses;
		}
		set
		{
			m_allowOnlyEmailAddresses = value;
		}
	}

	[Remote]
	public bool AllUrlZones
	{
		get
		{
			return m_allUrlZones;
		}
		set
		{
			m_allUrlZones = value;
		}
	}

	[Remote]
	public string EnabledClaimProviders
	{
		get
		{
			return m_enabledClaimProviders;
		}
		set
		{
			m_enabledClaimProviders = value;
		}
	}

	[Remote]
	public bool ForceClaims
	{
		get
		{
			return m_forceClaims;
		}
		set
		{
			m_forceClaims = value;
		}
	}

	[Remote]
	public int MaximumEntitySuggestions
	{
		get
		{
			return m_maximumEntitySuggestions;
		}
		set
		{
			m_maximumEntitySuggestions = value;
		}
	}

	[Remote]
	public PrincipalSource PrincipalSource
	{
		get
		{
			return m_principalSource;
		}
		set
		{
			m_principalSource = value;
		}
	}

	[Remote]
	public PrincipalType PrincipalType
	{
		get
		{
			return m_principalType;
		}
		set
		{
			m_principalType = value;
		}
	}

	[Remote]
	public string QueryString
	{
		get
		{
			return m_queryString;
		}
		set
		{
			m_queryString = value;
		}
	}

	[Remote]
	public bool Required
	{
		get
		{
			return m_required;
		}
		set
		{
			m_required = value;
		}
	}

	[Remote]
	public int SharePointGroupID
	{
		get
		{
			return m_sharePointGroupID;
		}
		set
		{
			m_sharePointGroupID = value;
		}
	}

	[Remote]
	public UrlZone UrlZone
	{
		get
		{
			return m_urlZone;
		}
		set
		{
			m_urlZone = value;
		}
	}

	[Remote]
	public bool UrlZoneSpecified
	{
		get
		{
			return m_urlZoneSpecified;
		}
		set
		{
			m_urlZoneSpecified = value;
		}
	}

	[Remote]
	public Microsoft.SharePoint.Client.Web Web
	{
		get
		{
			return m_web;
		}
		set
		{
			m_web = value;
		}
	}

	[Remote]
	public Guid WebApplicationID
	{
		get
		{
			return m_webApplicationID;
		}
		set
		{
			m_webApplicationID = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{ac9358c6-e9b1-4514-bf6e-106acbfb19ce}";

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
		writer.WriteAttributeString("Name", "AllowEmailAddresses");
		DataConvert.WriteValueToXmlElement(writer, AllowEmailAddresses, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "AllowMultipleEntities");
		DataConvert.WriteValueToXmlElement(writer, AllowMultipleEntities, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "AllowOnlyEmailAddresses");
		DataConvert.WriteValueToXmlElement(writer, AllowOnlyEmailAddresses, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "AllUrlZones");
		DataConvert.WriteValueToXmlElement(writer, AllUrlZones, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "EnabledClaimProviders");
		DataConvert.WriteValueToXmlElement(writer, EnabledClaimProviders, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "ForceClaims");
		DataConvert.WriteValueToXmlElement(writer, ForceClaims, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "MaximumEntitySuggestions");
		DataConvert.WriteValueToXmlElement(writer, MaximumEntitySuggestions, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PrincipalSource");
		DataConvert.WriteValueToXmlElement(writer, PrincipalSource, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PrincipalType");
		DataConvert.WriteValueToXmlElement(writer, PrincipalType, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "QueryString");
		DataConvert.WriteValueToXmlElement(writer, QueryString, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Required");
		DataConvert.WriteValueToXmlElement(writer, Required, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "SharePointGroupID");
		DataConvert.WriteValueToXmlElement(writer, SharePointGroupID, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "UrlZone");
		DataConvert.WriteValueToXmlElement(writer, UrlZone, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "UrlZoneSpecified");
		DataConvert.WriteValueToXmlElement(writer, UrlZoneSpecified, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "Web");
		DataConvert.WriteValueToXmlElement(writer, Web, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "WebApplicationID");
		DataConvert.WriteValueToXmlElement(writer, WebApplicationID, serializationContext);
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
		case "AllowEmailAddresses":
			flag = true;
			reader.ReadName();
			m_allowEmailAddresses = reader.ReadBoolean();
			break;
		case "AllowMultipleEntities":
			flag = true;
			reader.ReadName();
			m_allowMultipleEntities = reader.ReadBoolean();
			break;
		case "AllowOnlyEmailAddresses":
			flag = true;
			reader.ReadName();
			m_allowOnlyEmailAddresses = reader.ReadBoolean();
			break;
		case "AllUrlZones":
			flag = true;
			reader.ReadName();
			m_allUrlZones = reader.ReadBoolean();
			break;
		case "EnabledClaimProviders":
			flag = true;
			reader.ReadName();
			m_enabledClaimProviders = reader.ReadString();
			break;
		case "ForceClaims":
			flag = true;
			reader.ReadName();
			m_forceClaims = reader.ReadBoolean();
			break;
		case "MaximumEntitySuggestions":
			flag = true;
			reader.ReadName();
			m_maximumEntitySuggestions = reader.ReadInt32();
			break;
		case "PrincipalSource":
			flag = true;
			reader.ReadName();
			m_principalSource = reader.ReadEnum<PrincipalSource>();
			break;
		case "PrincipalType":
			flag = true;
			reader.ReadName();
			m_principalType = reader.ReadEnum<PrincipalType>();
			break;
		case "QueryString":
			flag = true;
			reader.ReadName();
			m_queryString = reader.ReadString();
			break;
		case "Required":
			flag = true;
			reader.ReadName();
			m_required = reader.ReadBoolean();
			break;
		case "SharePointGroupID":
			flag = true;
			reader.ReadName();
			m_sharePointGroupID = reader.ReadInt32();
			break;
		case "UrlZone":
			flag = true;
			reader.ReadName();
			m_urlZone = reader.ReadEnum<UrlZone>();
			break;
		case "UrlZoneSpecified":
			flag = true;
			reader.ReadName();
			m_urlZoneSpecified = reader.ReadBoolean();
			break;
		case "WebApplicationID":
			flag = true;
			reader.ReadName();
			m_webApplicationID = reader.ReadGuid();
			break;
		}
		return flag;
	}
}
