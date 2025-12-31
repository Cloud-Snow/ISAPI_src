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
public class UploadContext
{
	private string mimeTypeField;

	private byte[] uploadDataField;

	private NamedString[] mimeAttributesField;

	private XmlElement[] extensionsField;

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
	[XmlElement(DataType = "base64Binary")]
	public byte[] uploadData
	{
		get
		{
			return uploadDataField;
		}
		set
		{
			uploadDataField = value;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	[XmlElement("mimeAttributes")]
	public NamedString[] mimeAttributes
	{
		get
		{
			return mimeAttributesField;
		}
		set
		{
			mimeAttributesField = value;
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
	public UploadContext()
	{
	}
}
