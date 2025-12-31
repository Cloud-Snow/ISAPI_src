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
public class InteractionParams
{
	private StateChange portletStateChangeField;

	private string interactionStateField;

	private NamedString[] formParametersField;

	private UploadContext[] uploadContextsField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public StateChange portletStateChange
	{
		get
		{
			return portletStateChangeField;
		}
		set
		{
			portletStateChangeField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string interactionState
	{
		get
		{
			return interactionStateField;
		}
		set
		{
			interactionStateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("formParameters")]
	public NamedString[] formParameters
	{
		get
		{
			return formParametersField;
		}
		set
		{
			formParametersField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("uploadContexts")]
	public UploadContext[] uploadContexts
	{
		get
		{
			return uploadContextsField;
		}
		set
		{
			uploadContextsField = value;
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
	public InteractionParams()
	{
	}
}
