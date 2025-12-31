using System;
using System.Xml;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Provides the field names and optional field display names for the list provided by a Web Part that implements the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.IListProviderinterface" /> when the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IListProvider.ListProviderInit" /> event occurs.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartTable instead")]
public sealed class ListProviderInitEventArgs : InitEventArgs
{
	private string[] fieldList;

	private string[] fieldDisplayList;

	/// <summary>Gets or sets the list of field names passed to the event handler for the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.IListProvider.ListProviderInit" />event.</summary>
	/// <returns>An array of type string containing the field names in the provided list of data. These field names are displayed in the user interface if the <see cref="P:Microsoft.SharePoint.WebPartPages.Communication.ListProviderInitEventArgs.FieldDisplayList" /> is not given.</returns>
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

	/// <summary>Gets or sets the optional list of field display names passed to the event handler for the ListProviderInit event.</summary>
	/// <returns>An array of type string containing the optional field display names for the provided list of data.</returns>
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
		if (FieldList == null)
		{
			return;
		}
		if (FieldDisplayList != null && FieldList.Length != FieldDisplayList.Length)
		{
			throw new ConnectionFailedException();
		}
		if (encoding == ConnectionEncoding.HtmlEncode)
		{
			xmlWriter.WriteRaw("<ListProviderInitEventArgs>");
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
			xmlWriter.WriteRaw("</ListProviderInitEventArgs>");
			return;
		}
		xmlWriter.WriteStartElement("ListProviderInitEventArgs");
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

	internal override bool DeserializeInitEventArgs(string initArgs, ConnectionEncoding decoding)
	{
		return false;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ListProviderInitEventArgs" /> class.</summary>
	public ListProviderInitEventArgs()
	{
	}
}
