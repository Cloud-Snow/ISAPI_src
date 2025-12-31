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
public class Telecom
{
	private TelephoneNum telephoneField;

	private TelephoneNum faxField;

	private TelephoneNum mobileField;

	private TelephoneNum pagerField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public TelephoneNum telephone
	{
		get
		{
			return telephoneField;
		}
		set
		{
			telephoneField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public TelephoneNum fax
	{
		get
		{
			return faxField;
		}
		set
		{
			faxField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public TelephoneNum mobile
	{
		get
		{
			return mobileField;
		}
		set
		{
			mobileField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public TelephoneNum pager
	{
		get
		{
			return pagerField;
		}
		set
		{
			pagerField = value;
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
	public Telecom()
	{
	}
}
