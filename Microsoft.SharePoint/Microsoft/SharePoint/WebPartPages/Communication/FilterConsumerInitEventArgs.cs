using System;
using System.Collections;
using System.IO;
using System.Xml;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Provides data for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer.FilterConsumerInit" /> event. When a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer" /> interface fires the FilterConsumerInit event, an instance of this class is passed to a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider" /> or <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IRowProvider" /> interface that calls the <see cref="M:Microsoft.SharePoint.WebPartPages.Communication.IFilterProvider.FilterConsumerInit(System.Object,Microsoft.SharePoint.WebPartPages.Communication.FilterConsumerInitEventArgs)" /> event handler to handle the event.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartParameters instead")]
public sealed class FilterConsumerInitEventArgs : InitEventArgs
{
	private string[] fieldList;

	private string[] fieldDisplayList;

	/// <summary>Gets or sets the list of field names passed to the event handler for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer.FilterConsumerInit" />event.</summary>
	/// <returns>An array of type string containing the field names for the provided filter. These field names are displayed in the user interface if the <see cref="P:Microsoft.SharePoint.WebPartPages.Communication.FilterConsumerInitEventArgs.FieldDisplayList" /> is not given.</returns>
	public string[] FieldList
	{
		get
		{
			return fieldList;
		}
		set
		{
			fieldList = value;
		}
	}

	/// <summary>Gets or sets the optional list of field display names passed to the event handler for <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IFilterConsumer.FilterConsumerInit" />event.</summary>
	/// <returns>An array of type string containing the optional field display names for the provided filter.</returns>
	public string[] FieldDisplayList
	{
		get
		{
			return fieldDisplayList;
		}
		set
		{
			fieldDisplayList = value;
		}
	}

	internal override void SerializeInitEventArgs(XmlTextWriter xmlWriter, ConnectionEncoding encoding)
	{
		if (encoding == ConnectionEncoding.HtmlEncode)
		{
			xmlWriter.WriteRaw("<FilterConsumerInitEventArgs>");
			if (FieldList != null)
			{
				if (FieldDisplayList != null && FieldList.Length != FieldDisplayList.Length)
				{
					throw new ConnectionFailedException();
				}
				for (int i = 0; i < FieldList.Length; i++)
				{
					xmlWriter.WriteRaw("<Field ");
					xmlWriter.WriteRaw("FieldName='" + Connection.Encode(FieldList[i], encoding) + "' ");
					if (FieldDisplayList != null)
					{
						xmlWriter.WriteRaw("FieldDisplayName='" + Connection.Encode(FieldDisplayList[i], encoding) + "' ");
					}
					xmlWriter.WriteRaw("></Field>");
				}
			}
			xmlWriter.WriteRaw("</FilterConsumerInitEventArgs>");
		}
		else
		{
			if (FieldList == null)
			{
				return;
			}
			if (FieldDisplayList != null && FieldList.Length != FieldDisplayList.Length)
			{
				throw new ConnectionFailedException();
			}
			xmlWriter.WriteStartElement("FilterConsumerInitEventArgs");
			for (int j = 0; j < FieldList.Length; j++)
			{
				xmlWriter.WriteStartElement("Field");
				xmlWriter.WriteAttributeString("FieldName", Connection.Encode(FieldList[j], encoding));
				if (FieldDisplayList != null)
				{
					xmlWriter.WriteAttributeString("FieldDisplayName", Connection.Encode(FieldDisplayList[j], encoding));
				}
				xmlWriter.WriteEndElement();
			}
			xmlWriter.WriteEndElement();
		}
	}

	internal override bool DeserializeInitEventArgs(string initArgs, ConnectionEncoding decoding)
	{
		FieldList = null;
		FieldDisplayList = null;
		ArrayList arrayList = new ArrayList();
		ArrayList arrayList2 = new ArrayList();
		if (initArgs != null && initArgs != string.Empty)
		{
			XmlTextReader xmlTextReader = new XmlTextReader(new StringReader(Connection.Decode(initArgs, decoding)));
			xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
			if (xmlTextReader.Read() && xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "FilterConsumerInitEventArgs")
			{
				while (xmlTextReader.Read() && xmlTextReader.NodeType == XmlNodeType.Element && xmlTextReader.LocalName == "Field")
				{
					if (xmlTextReader.MoveToAttribute("FieldName"))
					{
						arrayList.Add(xmlTextReader.Value);
						if (xmlTextReader.MoveToAttribute("FieldDisplayName"))
						{
							arrayList2.Add(xmlTextReader.Value);
						}
						xmlTextReader.MoveToElement();
						continue;
					}
					return false;
				}
				if (arrayList.Count > 0)
				{
					FieldList = new string[arrayList.Count];
					for (int i = 0; i < arrayList.Count; i++)
					{
						FieldList[i] = (string)arrayList[i];
					}
					if (arrayList2.Count > 0)
					{
						if (arrayList2.Count != arrayList.Count)
						{
							throw new ConnectionFailedException();
						}
						FieldDisplayList = new string[arrayList2.Count];
						for (int j = 0; j < arrayList2.Count; j++)
						{
							FieldDisplayList[j] = (string)arrayList2[j];
						}
					}
					return true;
				}
			}
		}
		return false;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.FilterConsumerInitEventArgs" /> class.</summary>
	public FilterConsumerInitEventArgs()
	{
	}
}
