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
public class DestroyFailed
{
	private string portletHandleField;

	private string reasonField;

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
	public string reason
	{
		get
		{
			return reasonField;
		}
		set
		{
			reasonField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public DestroyFailed()
	{
	}
}
