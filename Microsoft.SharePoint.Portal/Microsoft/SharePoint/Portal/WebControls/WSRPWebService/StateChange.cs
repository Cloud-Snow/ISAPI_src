using System;
using System.Xml.Serialization;

namespace Microsoft.SharePoint.Portal.WebControls.WSRPWebService;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[Serializable]
[XmlType(Namespace = "urn:oasis:names:tc:wsrp:v1:types")]
public enum StateChange
{
	/// <summary />
	readWrite,
	/// <summary />
	cloneBeforeWrite,
	/// <summary />
	readOnly
}
