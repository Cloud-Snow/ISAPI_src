using System;
using System.Security.Permissions;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls.WSRPWebService;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlType(Namespace = "urn:oasis:names:tc:wsrp:v1:types")]
public class RuntimeContext
{
	private string userAuthenticationField;

	private string portletInstanceKeyField;

	private string namespacePrefixField;

	private Templates templatesField;

	private string sessionIDField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string userAuthentication
	{
		get
		{
			return userAuthenticationField;
		}
		set
		{
			userAuthenticationField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string portletInstanceKey
	{
		get
		{
			return portletInstanceKeyField;
		}
		set
		{
			portletInstanceKeyField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string namespacePrefix
	{
		get
		{
			return namespacePrefixField;
		}
		set
		{
			namespacePrefixField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public Templates templates
	{
		get
		{
			return templatesField;
		}
		set
		{
			templatesField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string sessionID
	{
		get
		{
			return sessionIDField;
		}
		set
		{
			sessionIDField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("extensions")]
	public XmlElement[] extensions
	{
		get
		{
			return extensionsField;
		}
		set
		{
			extensionsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public RuntimeContext()
	{
	}
}
