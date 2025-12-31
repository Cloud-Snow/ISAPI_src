using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.ServiceModel.Syndication;
using System.Text;
using System.Xml.Linq;
using System.Xml.Schema;
using System.Xml.Serialization;
using Microsoft.Office.Server.Internal.Resources;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents a list of <see cref="T:Microsoft.Office.Server.ActivityFeed.Link" /> objects, and information for displaying them in a syndication feed.</summary>
[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("xsd", "3.5.21022.8")]
[Serializable]
[XmlType(Namespace = "AF")]
public class List
{
	private long sizeField;

	private string separatorField;

	private Link[] itemsField;

	/// <summary>Gets or sets a value indicating the size of the list.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public long Size
	{
		get
		{
			return sizeField;
		}
		set
		{
			sizeField = value;
		}
	}

	/// <summary>Gets or sets a string value that should be used to separate items in the feed display.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public string Separator
	{
		get
		{
			return separatorField;
		}
		set
		{
			separatorField = value;
		}
	}

	/// <summary>Gets a list containing the <see cref="T:Microsoft.Office.Server.ActivityFeed.Link" /> objects stored in this object.</summary>
	[XmlElement("Items", Form = XmlSchemaForm.Unqualified)]
	public Link[] Items
	{
		get
		{
			return itemsField;
		}
		set
		{
			itemsField = value;
		}
	}

	/// <summary>Converts the list of <see cref="T:Microsoft.Office.Server.ActivityFeed.Link" /> objects into a string.</summary>
	/// <param name="ct">The ContentType to be returned. If the ContentType is PlainText and the Separator property has been set, that value will be used to separate the items. Otherwise a newline (\n) will be used. If the ContentType is Html and the Separator property has been set, the list will be returned as an HTML ordered list.</param>
	/// <param name="ci">The CultureInfo for the string to be returned.</param>
	public string ListToString(ContentType ct, CultureInfo ci)
	{
		StringBuilder stringBuilder = new StringBuilder(string.Empty);
		checked
		{
			switch (ct)
			{
			case ContentType.PlainText:
				if (Items != null && Items.Length > 0)
				{
					stringBuilder.Append("\n");
					for (int k = 0; k < Items.Length; k++)
					{
						if (Items[k] == null)
						{
							stringBuilder.Append(k.ToString((IFormatProvider)ci.GetFormat(typeof(NumberFormatInfo))) + StringResourceManager.GetString(LocStringId.ActivityFeedListItemSeparatorColon));
						}
						else
						{
							StringBuilder stringBuilder4 = Items[k].ItemToString(ct, ci, k);
							if (stringBuilder4 != null)
							{
								stringBuilder.Append(stringBuilder4.ToString());
							}
						}
						if (string.IsNullOrEmpty(Separator))
						{
							stringBuilder.Append("\n");
						}
						else
						{
							stringBuilder.Append(StringResourceManager.GetString(LocStringId.ActivityFeedListItemSeparatorComma));
						}
					}
				}
				return stringBuilder.ToString();
			case ContentType.Html:
				if (!string.IsNullOrEmpty(Separator))
				{
					bool flag = true;
					for (int i = 0; i < Items.Length; i++)
					{
						if (!flag)
						{
							stringBuilder.Append(Separator);
						}
						flag = false;
						StringBuilder stringBuilder2 = Items[i].ItemToString(ct, ci, i, Separator);
						if (stringBuilder2 != null)
						{
							stringBuilder.Append(stringBuilder2.ToString());
						}
					}
				}
				else
				{
					stringBuilder.Append("<ol>");
					for (int j = 0; j < Items.Length; j++)
					{
						StringBuilder stringBuilder3 = Items[j].ItemToString(ct, ci, j);
						if (stringBuilder3 != null)
						{
							stringBuilder.Append(stringBuilder3);
						}
					}
					stringBuilder.Append("</ol>");
				}
				return stringBuilder.ToString();
			default:
				return null;
			}
		}
	}

	internal void CreateElementExtensions(SyndicationItem si)
	{
		if (si == null)
		{
			throw new ArgumentNullException("si");
		}
		if (Items != null && Items.Length > 0)
		{
			si.ElementExtensions.Add("Size", "AF", Items.Length);
			if (!string.IsNullOrEmpty(Separator))
			{
				si.ElementExtensions.Add("Separator", "AF", Separator);
			}
			XNamespace xNamespace = "AF";
			XElement xElement = new XElement(xNamespace + "List");
			for (int i = 0; i < Items.Length; i = checked(i + 1))
			{
				xElement.Add(Items[i].GetSerializedXml("Link"));
			}
			si.ElementExtensions.Add(xElement.CreateReader());
		}
	}

	/// <summary>Creates an instance of a List object.</summary>
	public List()
	{
	}
}
