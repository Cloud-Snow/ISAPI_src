using System;
using System.Xml.Serialization;

namespace Microsoft.Office.Server.Search.Administration;

[Serializable]
[XmlType(Namespace = "http://schemas.microsoft.com/searchserver/")]
public enum RuleType
{
	/// <summary />
	WebAddress,
	/// <summary />
	PropertyQuery,
	/// <summary />
	ContentSource,
	/// <summary />
	AllContent
}
