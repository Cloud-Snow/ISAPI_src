using System;
using System.Xml.Serialization;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>The format in which a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.ConsoleErrorDisplay" /> control object is renders itself.</summary>
[Serializable]
[XmlType(Namespace = "urn:prime-schema")]
public enum ConsoleErrorDisplayType
{
	/// <summary>Display the appropriate message, which may include general information or an error message. </summary>
	Message,
	/// <summary>Display the image that is appropriate for the current message type.</summary>
	Image,
	/// <summary>Display a link for dismissing the message.</summary>
	DismissalLink
}
