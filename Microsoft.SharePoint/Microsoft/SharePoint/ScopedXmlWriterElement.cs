using System.Xml;

namespace Microsoft.SharePoint;

internal class ScopedXmlWriterElement : ScopedObjectUsage<XmlWriter>
{
	public ScopedXmlWriterElement(XmlWriter writer, string prefix, string localName, string ns)
		: base(writer, (UsageCloser)Closer)
	{
		writer.WriteStartElement(prefix, localName, ns);
	}

	private static void Closer(XmlWriter writer, ScopedObjectUsage<XmlWriter> wrapper)
	{
		writer.WriteEndElement();
	}
}
