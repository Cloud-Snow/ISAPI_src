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
public class PortletDescription
{
	private string portletHandleField;

	private MarkupType[] markupTypesField;

	private string groupIDField;

	private LocalizedString descriptionField;

	private LocalizedString shortTitleField;

	private LocalizedString titleField;

	private LocalizedString displayNameField;

	private LocalizedString[] keywordsField;

	private string[] userCategoriesField;

	private string[] userProfileItemsField;

	private bool usesMethodGetField;

	private bool defaultMarkupSecureField;

	private bool onlySecureField;

	private bool userContextStoredInSessionField;

	private bool templatesStoredInSessionField;

	private bool hasUserSpecificStateField;

	private bool doesUrlTemplateProcessingField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string portletHandle
	{
		get
		{
			return portletHandleField;
		}
		set
		{
			portletHandleField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("markupTypes")]
	public MarkupType[] markupTypes
	{
		get
		{
			return markupTypesField;
		}
		set
		{
			markupTypesField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string groupID
	{
		get
		{
			return groupIDField;
		}
		set
		{
			groupIDField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LocalizedString description
	{
		get
		{
			return descriptionField;
		}
		set
		{
			descriptionField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LocalizedString shortTitle
	{
		get
		{
			return shortTitleField;
		}
		set
		{
			shortTitleField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LocalizedString title
	{
		get
		{
			return titleField;
		}
		set
		{
			titleField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public LocalizedString displayName
	{
		get
		{
			return displayNameField;
		}
		set
		{
			displayNameField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("keywords")]
	public LocalizedString[] keywords
	{
		get
		{
			return keywordsField;
		}
		set
		{
			keywordsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("userCategories")]
	public string[] userCategories
	{
		get
		{
			return userCategoriesField;
		}
		set
		{
			userCategoriesField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("userProfileItems")]
	public string[] userProfileItems
	{
		get
		{
			return userProfileItemsField;
		}
		set
		{
			userProfileItemsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(false)]
	public bool usesMethodGet
	{
		get
		{
			return usesMethodGetField;
		}
		set
		{
			usesMethodGetField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(false)]
	public bool defaultMarkupSecure
	{
		get
		{
			return defaultMarkupSecureField;
		}
		set
		{
			defaultMarkupSecureField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(false)]
	public bool onlySecure
	{
		get
		{
			return onlySecureField;
		}
		set
		{
			onlySecureField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(false)]
	public bool userContextStoredInSession
	{
		get
		{
			return userContextStoredInSessionField;
		}
		set
		{
			userContextStoredInSessionField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(false)]
	public bool templatesStoredInSession
	{
		get
		{
			return templatesStoredInSessionField;
		}
		set
		{
			templatesStoredInSessionField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(false)]
	public bool hasUserSpecificState
	{
		get
		{
			return hasUserSpecificStateField;
		}
		set
		{
			hasUserSpecificStateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(false)]
	public bool doesUrlTemplateProcessing
	{
		get
		{
			return doesUrlTemplateProcessingField;
		}
		set
		{
			doesUrlTemplateProcessingField = value;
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
	public PortletDescription()
	{
		usesMethodGetField = false;
		defaultMarkupSecureField = false;
		onlySecureField = false;
		userContextStoredInSessionField = false;
		templatesStoredInSessionField = false;
		hasUserSpecificStateField = false;
		doesUrlTemplateProcessingField = false;
	}
}
