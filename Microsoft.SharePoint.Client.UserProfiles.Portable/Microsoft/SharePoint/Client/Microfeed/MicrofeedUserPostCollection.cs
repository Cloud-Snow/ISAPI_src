using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedUserPostCollection", ValueObject = true, ServerTypeId = "{50d012c7-fcaf-4ab0-acf3-c622acfd31fb}")]
public class MicrofeedUserPostCollection : ClientValueObjectCollection<MicrofeedUserPosts>
{
	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{50d012c7-fcaf-4ab0-acf3-c622acfd31fb}";

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override void WriteToXml(XmlWriter writer, SerializationContext serializationContext)
	{
		if (writer == null)
		{
			throw new ArgumentNullException("writer");
		}
		if (serializationContext == null)
		{
			throw new ArgumentNullException("serializationContext");
		}
		base.WriteToXml(writer, serializationContext);
	}
}
