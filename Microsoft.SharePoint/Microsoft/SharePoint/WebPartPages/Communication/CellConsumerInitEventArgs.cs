using System;
using System.Xml;

namespace Microsoft.SharePoint.WebPartPages.Communication;

/// <summary>Identifies the initial argument structure for design time creation. These arguments are passed to the connected Web Part as part of the <see cref="E:Microsoft.SharePoint.WebPartPages.Communication.ICellConsumer.CellConsumerInit" /> event to tell the connected Web Part what the name and display name of the cell is.</summary>
[Obsolete("Use System.Web.UI.WebControls.WebParts.IWebPartField instead")]
public sealed class CellConsumerInitEventArgs : InitEventArgs
{
	private string fieldName;

	private string fieldDisplayName;

	/// <summary>Gets or sets the name of the cell. </summary>
	/// <returns>A string that represents the name of the cell. It is displayed in the user interface if the <see cref="P:Microsoft.SharePoint.WebPartPages.Communication.CellConsumerInitEventArgs.FieldDisplayName" /> is not given.</returns>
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
	/// <returns>String Display name of the cell. This value is optional.</returns>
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
		if (encoding == ConnectionEncoding.HtmlEncode)
		{
			xmlWriter.WriteRaw("<CellConsumerInitEventArgs");
			if (FieldName != null)
			{
				xmlWriter.WriteRaw(" FieldName='" + Connection.Encode(FieldName, encoding) + "' ");
				if (FieldDisplayName != null && FieldDisplayName.Length > 0)
				{
					xmlWriter.WriteRaw("FieldDisplayName='" + Connection.Encode(FieldDisplayName, encoding) + "' ");
				}
			}
			xmlWriter.WriteRaw("></CellConsumerInitEventArgs>");
		}
		else if (FieldName != null)
		{
			xmlWriter.WriteStartElement("CellConsumerInitEventArgs");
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

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.Communication.CellConsumerInitEventArgs" /> class.</summary>
	public CellConsumerInitEventArgs()
	{
	}
}
