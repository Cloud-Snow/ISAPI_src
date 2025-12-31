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
public class performBlockingInteraction
{
	private RegistrationContext registrationContextField;

	private PortletContext portletContextField;

	private RuntimeContext runtimeContextField;

	private UserContext userContextField;

	private MarkupParams markupParamsField;

	private InteractionParams interactionParamsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement(IsNullable = true)]
	public RegistrationContext registrationContext
	{
		get
		{
			return registrationContextField;
		}
		set
		{
			registrationContextField = value;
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
	public RuntimeContext runtimeContext
	{
		get
		{
			return runtimeContextField;
		}
		set
		{
			runtimeContextField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement(IsNullable = true)]
	public UserContext userContext
	{
		get
		{
			return userContextField;
		}
		set
		{
			userContextField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public MarkupParams markupParams
	{
		get
		{
			return markupParamsField;
		}
		set
		{
			markupParamsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public InteractionParams interactionParams
	{
		get
		{
			return interactionParamsField;
		}
		set
		{
			interactionParamsField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public performBlockingInteraction()
	{
	}
}
