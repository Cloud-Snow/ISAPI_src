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
public class MarkupParams
{
	private bool secureClientCommunicationField;

	private string[] localesField;

	private string[] mimeTypesField;

	private string modeField;

	private string windowStateField;

	private ClientData clientDataField;

	private string navigationalStateField;

	private string[] markupCharacterSetsField;

	private string validateTagField;

	private string[] validNewModesField;

	private string[] validNewWindowStatesField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public bool secureClientCommunication
	{
		get
		{
			return secureClientCommunicationField;
		}
		set
		{
			secureClientCommunicationField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("locales")]
	public string[] locales
	{
		get
		{
			return localesField;
		}
		set
		{
			localesField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("mimeTypes")]
	public string[] mimeTypes
	{
		get
		{
			return mimeTypesField;
		}
		set
		{
			mimeTypesField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string mode
	{
		get
		{
			return modeField;
		}
		set
		{
			modeField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string windowState
	{
		get
		{
			return windowStateField;
		}
		set
		{
			windowStateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ClientData clientData
	{
		get
		{
			return clientDataField;
		}
		set
		{
			clientDataField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string navigationalState
	{
		get
		{
			return navigationalStateField;
		}
		set
		{
			navigationalStateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("markupCharacterSets")]
	public string[] markupCharacterSets
	{
		get
		{
			return markupCharacterSetsField;
		}
		set
		{
			markupCharacterSetsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string validateTag
	{
		get
		{
			return validateTagField;
		}
		set
		{
			validateTagField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("validNewModes")]
	public string[] validNewModes
	{
		get
		{
			return validNewModesField;
		}
		set
		{
			validNewModesField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("validNewWindowStates")]
	public string[] validNewWindowStates
	{
		get
		{
			return validNewWindowStatesField;
		}
		set
		{
			validNewWindowStatesField = value;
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
	public MarkupParams()
	{
	}
}
