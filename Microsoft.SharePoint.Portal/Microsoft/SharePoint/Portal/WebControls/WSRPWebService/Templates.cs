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
public class Templates
{
	private string defaultTemplateField;

	private string blockingActionTemplateField;

	private string renderTemplateField;

	private string resourceTemplateField;

	private string secureDefaultTemplateField;

	private string secureBlockingActionTemplateField;

	private string secureRenderTemplateField;

	private string secureResourceTemplateField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement(IsNullable = true)]
	public string defaultTemplate
	{
		get
		{
			return defaultTemplateField;
		}
		set
		{
			defaultTemplateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string blockingActionTemplate
	{
		get
		{
			return blockingActionTemplateField;
		}
		set
		{
			blockingActionTemplateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string renderTemplate
	{
		get
		{
			return renderTemplateField;
		}
		set
		{
			renderTemplateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string resourceTemplate
	{
		get
		{
			return resourceTemplateField;
		}
		set
		{
			resourceTemplateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement(IsNullable = true)]
	public string secureDefaultTemplate
	{
		get
		{
			return secureDefaultTemplateField;
		}
		set
		{
			secureDefaultTemplateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string secureBlockingActionTemplate
	{
		get
		{
			return secureBlockingActionTemplateField;
		}
		set
		{
			secureBlockingActionTemplateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string secureRenderTemplate
	{
		get
		{
			return secureRenderTemplateField;
		}
		set
		{
			secureRenderTemplateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string secureResourceTemplate
	{
		get
		{
			return secureResourceTemplateField;
		}
		set
		{
			secureResourceTemplateField = value;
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
	public Templates()
	{
	}
}
