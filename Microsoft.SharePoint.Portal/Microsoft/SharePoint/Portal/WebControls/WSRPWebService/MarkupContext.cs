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
public class MarkupContext
{
	private bool useCachedMarkupField;

	private string mimeTypeField;

	private string markupStringField;

	private byte[] markupBinaryField;

	private string localeField;

	private bool requiresUrlRewritingField;

	private CacheControl cacheControlField;

	private string preferredTitleField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(false)]
	public bool useCachedMarkup
	{
		get
		{
			return useCachedMarkupField;
		}
		set
		{
			useCachedMarkupField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string mimeType
	{
		get
		{
			return mimeTypeField;
		}
		set
		{
			mimeTypeField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string markupString
	{
		get
		{
			return markupStringField;
		}
		set
		{
			markupStringField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement(DataType = "base64Binary")]
	public byte[] markupBinary
	{
		get
		{
			return markupBinaryField;
		}
		set
		{
			markupBinaryField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string locale
	{
		get
		{
			return localeField;
		}
		set
		{
			localeField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[DefaultValue(false)]
	public bool requiresUrlRewriting
	{
		get
		{
			return requiresUrlRewritingField;
		}
		set
		{
			requiresUrlRewritingField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public CacheControl cacheControl
	{
		get
		{
			return cacheControlField;
		}
		set
		{
			cacheControlField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string preferredTitle
	{
		get
		{
			return preferredTitleField;
		}
		set
		{
			preferredTitleField = value;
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
	public MarkupContext()
	{
		useCachedMarkupField = false;
		requiresUrlRewritingField = false;
	}
}
