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
public class UserProfile
{
	private PersonName nameField;

	private DateTime bdateField;

	private bool bdateFieldSpecified;

	private string genderField;

	private EmployerInfo employerInfoField;

	private Contact homeInfoField;

	private Contact businessInfoField;

	private XmlElement[] extensionsField;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public PersonName name
	{
		get
		{
			return nameField;
		}
		set
		{
			nameField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public DateTime bdate
	{
		get
		{
			return bdateField;
		}
		set
		{
			bdateField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlIgnore]
	public bool bdateSpecified
	{
		get
		{
			return bdateFieldSpecified;
		}
		set
		{
			bdateFieldSpecified = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string gender
	{
		get
		{
			return genderField;
		}
		set
		{
			genderField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public EmployerInfo employerInfo
	{
		get
		{
			return employerInfoField;
		}
		set
		{
			employerInfoField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public Contact homeInfo
	{
		get
		{
			return homeInfoField;
		}
		set
		{
			homeInfoField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public Contact businessInfo
	{
		get
		{
			return businessInfoField;
		}
		set
		{
			businessInfoField = value;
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
	public UserProfile()
	{
	}
}
