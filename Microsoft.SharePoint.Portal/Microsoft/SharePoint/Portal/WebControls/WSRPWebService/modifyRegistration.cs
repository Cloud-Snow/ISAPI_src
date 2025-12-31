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
public class modifyRegistration
{
	private RegistrationContext registrationContextField;

	private RegistrationData registrationDataField;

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
	public RegistrationData registrationData
	{
		get
		{
			return registrationDataField;
		}
		set
		{
			registrationDataField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public modifyRegistration()
	{
	}
}
