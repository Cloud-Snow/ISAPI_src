using System;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls.WSRPWebService;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlType(Namespace = "urn:oasis:names:tc:wsrp:v1:types")]
public class UpdateResponse
{
	private SessionContext sessionContextField;

	private PortletContext portletContextField;

	private MarkupContext markupContextField;

	private string navigationalStateField;

	private string newWindowStateField;

	private string newModeField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SessionContext sessionContext
	{
		get
		{
			return sessionContextField;
		}
		set
		{
			sessionContextField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public PortletContext portletContext
	{
		get
		{
			return portletContextField;
		}
		set
		{
			portletContextField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MarkupContext markupContext
	{
		get
		{
			return markupContextField;
		}
		set
		{
			markupContextField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement(IsNullable = true)]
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
	public string newWindowState
	{
		get
		{
			return newWindowStateField;
		}
		set
		{
			newWindowStateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string newMode
	{
		get
		{
			return newModeField;
		}
		set
		{
			newModeField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public UpdateResponse()
	{
	}
}
