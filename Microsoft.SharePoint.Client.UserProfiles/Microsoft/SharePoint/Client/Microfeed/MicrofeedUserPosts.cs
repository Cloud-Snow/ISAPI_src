using System;
using System.ComponentModel;
using System.Xml;

namespace Microsoft.SharePoint.Client.Microfeed;

[ScriptType("SP.Microfeed.MicrofeedUserPosts", ValueObject = true, ServerTypeId = "{c3fd2c40-e620-4307-a653-c0c28fc197eb}")]
public sealed class MicrofeedUserPosts : ClientValueObject
{
	private string m_accountName;

	private MicrofeedPostOptionCollection m_postOptions;

	[Remote]
	public string AccountName
	{
		get
		{
			return m_accountName;
		}
		set
		{
			m_accountName = value;
		}
	}

	[Remote]
	public MicrofeedPostOptionCollection PostOptions
	{
		get
		{
			return m_postOptions;
		}
		set
		{
			m_postOptions = value;
		}
	}

	[EditorBrowsable(EditorBrowsableState.Never)]
	public override string TypeId => "{c3fd2c40-e620-4307-a653-c0c28fc197eb}";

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
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "AccountName");
		DataConvert.WriteValueToXmlElement(writer, AccountName, serializationContext);
		writer.WriteEndElement();
		writer.WriteStartElement("Property");
		writer.WriteAttributeString("Name", "PostOptions");
		DataConvert.WriteValueToXmlElement(writer, PostOptions, serializationContext);
		writer.WriteEndElement();
		base.WriteToXml(writer, serializationContext);
	}

	protected override bool InitOnePropertyFromJson(string peekedName, JsonReader reader)
	{
		bool flag = base.InitOnePropertyFromJson(peekedName, reader);
		if (flag)
		{
			return flag;
		}
		string text;
		if ((text = peekedName) != null && text == "AccountName")
		{
			flag = true;
			reader.ReadName();
			m_accountName = reader.ReadString();
		}
		return flag;
	}
}
