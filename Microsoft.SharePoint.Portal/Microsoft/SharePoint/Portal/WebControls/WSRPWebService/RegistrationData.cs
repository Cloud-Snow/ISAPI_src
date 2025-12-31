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
public class RegistrationData
{
	private string consumerNameField;

	private string consumerAgentField;

	private bool methodGetSupportedField;

	private string[] consumerModesField;

	private string[] consumerWindowStatesField;

	private string[] consumerUserScopesField;

	private string[] customUserProfileDataField;

	private Property[] registrationPropertiesField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string consumerName
	{
		get
		{
			return consumerNameField;
		}
		set
		{
			consumerNameField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string consumerAgent
	{
		get
		{
			return consumerAgentField;
		}
		set
		{
			consumerAgentField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public bool methodGetSupported
	{
		get
		{
			return methodGetSupportedField;
		}
		set
		{
			methodGetSupportedField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("consumerModes")]
	public string[] consumerModes
	{
		get
		{
			return consumerModesField;
		}
		set
		{
			consumerModesField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("consumerWindowStates")]
	public string[] consumerWindowStates
	{
		get
		{
			return consumerWindowStatesField;
		}
		set
		{
			consumerWindowStatesField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("consumerUserScopes")]
	public string[] consumerUserScopes
	{
		get
		{
			return consumerUserScopesField;
		}
		set
		{
			consumerUserScopesField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("customUserProfileData")]
	public string[] customUserProfileData
	{
		get
		{
			return customUserProfileDataField;
		}
		set
		{
			customUserProfileDataField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("registrationProperties")]
	public Property[] registrationProperties
	{
		get
		{
			return registrationPropertiesField;
		}
		set
		{
			registrationPropertiesField = value;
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
	public RegistrationData()
	{
	}
}
