using System;
using System.ComponentModel;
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
public class ServiceDescription
{
	private bool requiresRegistrationField;

	private PortletDescription[] offeredPortletsField;

	private ItemDescription[] userCategoryDescriptionsField;

	private ItemDescription[] customUserProfileItemDescriptionsField;

	private ItemDescription[] customWindowStateDescriptionsField;

	private ItemDescription[] customModeDescriptionsField;

	private CookieProtocol requiresInitCookieField;

	private ModelDescription registrationPropertyDescriptionField;

	private string[] localesField;

	private ResourceList resourceListField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public bool requiresRegistration
	{
		get
		{
			return requiresRegistrationField;
		}
		set
		{
			requiresRegistrationField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("offeredPortlets")]
	public PortletDescription[] offeredPortlets
	{
		get
		{
			return offeredPortletsField;
		}
		set
		{
			offeredPortletsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("userCategoryDescriptions")]
	public ItemDescription[] userCategoryDescriptions
	{
		get
		{
			return userCategoryDescriptionsField;
		}
		set
		{
			userCategoryDescriptionsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("customUserProfileItemDescriptions")]
	public ItemDescription[] customUserProfileItemDescriptions
	{
		get
		{
			return customUserProfileItemDescriptionsField;
		}
		set
		{
			customUserProfileItemDescriptionsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("customWindowStateDescriptions")]
	public ItemDescription[] customWindowStateDescriptions
	{
		get
		{
			return customWindowStateDescriptionsField;
		}
		set
		{
			customWindowStateDescriptionsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("customModeDescriptions")]
	public ItemDescription[] customModeDescriptions
	{
		get
		{
			return customModeDescriptionsField;
		}
		set
		{
			customModeDescriptionsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(CookieProtocol.none)]
	public CookieProtocol requiresInitCookie
	{
		get
		{
			return requiresInitCookieField;
		}
		set
		{
			requiresInitCookieField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ModelDescription registrationPropertyDescription
	{
		get
		{
			return registrationPropertyDescriptionField;
		}
		set
		{
			registrationPropertyDescriptionField = value;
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
	public ResourceList resourceList
	{
		get
		{
			return resourceListField;
		}
		set
		{
			resourceListField = value;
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
	public ServiceDescription()
	{
		requiresInitCookieField = CookieProtocol.none;
	}
}
