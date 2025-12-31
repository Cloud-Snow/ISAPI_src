using System;
using System.Xml;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Holds the data structure that is initialized when an ICellProvider Web Part creates a connection and fires a <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer.CellConsumerInit" /> event to an <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer" /> interface. Cannot be inherited. </summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartField instead")]
public sealed class CellProviderInitEventArgs : InitEventArgs
{
	private string fieldName;

	private string fieldDisplayName;

	/// <summary>Gets or sets the name of the cell. </summary>
	/// <returns>The field name of the cell value provided to the ICellConsumer Web Part. It is displayed in the user interface if the <see cref="P:Microsoft.SharePoint.WebPartPages.Communication.CellProviderInitEventArgs.FieldDisplayName" /> is not given.</returns>
	public string FieldName
	{
		get
		{
			return fieldName;
		}
		set
		{
			fieldName = value;
		}
	}

	/// <summary>Gets or sets the display name of the cell. </summary>
	/// <returns>The field display name of the cell value provided to the ICellConsumer Web Part. This value is optional.</returns>
	public string FieldDisplayName
	{
		get
		{
			return fieldDisplayName;
		}
		set
		{
			fieldDisplayName = value;
		}
	}

	internal override void SerializeInitEventArgs(XmlTextWriter xmlWriter, ConnectionEncoding encoding)
	{
		if (FieldName == null)
		{
			return;
		}
		if (encoding == ConnectionEncoding.HtmlEncode)
		{
			xmlWriter.WriteRaw("<CellProviderInitEventArgs");
			xmlWriter.WriteRaw(" FieldName='" + Connection.Encode(FieldName, encoding) + "' ");
			if (FieldDisplayName != null && FieldDisplayName.Length > 0)
			{
				xmlWriter.WriteRaw("FieldDisplayName='" + Connection.Encode(FieldDisplayName, encoding) + "' ");
			}
			xmlWriter.WriteRaw("></CellProviderInitEventArgs>");
		}
		else
		{
			xmlWriter.WriteStartElement("CellProviderInitEventArgs");
			xmlWriter.WriteAttributeString("FieldName", Connection.Encode(FieldName, encoding));
			if (FieldDisplayName != null && FieldDisplayName.Length > 0)
			{
				xmlWriter.WriteAttributeString("FieldDisplayName", Connection.Encode(FieldDisplayName, encoding));
			}
			xmlWriter.WriteEndElement();
		}
	}

	internal override bool DeserializeInitEventArgs(string initArgs, ConnectionEncoding decoding)
	{
		return false;
	}

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.CellProviderInitEventArgs" /> class.</summary>
	public CellProviderInitEventArgs()
	{
	}
}
