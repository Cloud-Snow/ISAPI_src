using System;
using System.Xml;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Represents the object type returned by the <see cref="M:Microsoft.SharePoint.WebPartPages.WebPart.GetInitEventArgs(System.String)" /> method.</summary>
[Obsolete("Use ConnectionProvider or ConnectionConsumer attribute to create ConnectionPoint instead.")]
public class InitEventArgs : EventArgs
{
	internal virtual void SerializeInitEventArgs(XmlTextWriter xmlWriter, ConnectionEncoding encoding)
	{
	}

	internal virtual bool DeserializeInitEventArgs(string initArgs, ConnectionEncoding decoding)
	{
		return false;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.InitEventArgs" /> class.</summary>
	public InitEventArgs()
	{
	}
}
