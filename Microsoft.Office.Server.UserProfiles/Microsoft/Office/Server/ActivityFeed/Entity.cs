using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.ServiceModel.Syndication;
using System.Text;
using System.Xml.Schema;
using System.Xml.Serialization;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Represents a user who is the owner or publisher of a feed.</summary>
[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("xsd", "3.5.21022.8")]
[Serializable]
[XmlType(Namespace = "AF")]
public class Entity
{
	public const string AFTag_Picture = "Picture";

	public const string AFTag_Type = "Type";

	private string accountNameField;

	private string emailField;

	private string typeField;

	private string nameField;

	private string hrefField;

	private string pictureField;

	private long idField;

	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public string AccountName
	{
		get
		{
			return accountNameField;
		}
		set
		{
			accountNameField = value;
		}
	}

	/// <summary>Gets or sets a string representing the e-mail address for this Entity object.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public string Email
	{
		get
		{
			return emailField;
		}
		set
		{
			emailField = value;
		}
	}

	/// <summary>Gets or sets a string value representing the type of this Entity object.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public string Type
	{
		get
		{
			return typeField;
		}
		set
		{
			typeField = value;
		}
	}

	/// <summary>Gets or sets a string value representing the name of this Entity object.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public string Name
	{
		get
		{
			return nameField;
		}
		set
		{
			nameField = value;
		}
	}

	/// <summary>Gets or sets a string representing a URL for this Entity object.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified, DataType = "anyURI")]
	public string Href
	{
		get
		{
			if (!string.IsNullOrEmpty(hrefField))
			{
				string text = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(hrefField, ServerApplication.CurrentUrlZone);
				if (!string.IsNullOrEmpty(text))
				{
					return text;
				}
			}
			return hrefField;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				string text = SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(value);
				hrefField = text;
			}
			else
			{
				hrefField = value;
			}
		}
	}

	/// <summary>Gets or sets a string value representing the location of a picture for this Entity object.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified, DataType = "anyURI")]
	public string Picture
	{
		get
		{
			if (!string.IsNullOrEmpty(pictureField))
			{
				string text = SPFarm.Local.AlternateUrlCollections.DeserializeUrlFromStorage(pictureField, ServerApplication.CurrentUrlZone);
				if (!string.IsNullOrEmpty(text))
				{
					return text;
				}
			}
			return pictureField;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				string text = SPFarm.Local.AlternateUrlCollections.SerializeUrlForStorage(value);
				pictureField = text;
			}
			else
			{
				pictureField = value;
			}
		}
	}

	/// <summary>Gets or sets an identifier for this Entity object.</summary>
	[XmlElement(Form = XmlSchemaForm.Unqualified)]
	public long Id
	{
		get
		{
			return idField;
		}
		set
		{
			idField = value;
		}
	}

	/// <summary>Returns the name of the entity as a string.</summary>
	/// <param name="ct">The ContentType of the string. If the ContentType is Html, then the string will be a hyperlink tag containing the Name and Href properties of this Entity.</param>
	/// <param name="ci">The CultureInfo of the string value to be returned.</param>
	public string EntityToString(ContentType ct, CultureInfo ci)
	{
		StringBuilder stringBuilder = new StringBuilder(string.Empty);
		string text = ((!string.IsNullOrEmpty(Name) && !string.IsNullOrEmpty(Email)) ? Name : ((!string.IsNullOrEmpty(Email)) ? Email : (string.IsNullOrEmpty(Name) ? string.Empty : Name)));
		switch (ct)
		{
		case ContentType.PlainText:
			stringBuilder.Append(text);
			if (!string.IsNullOrEmpty(Href))
			{
				stringBuilder.Append(" Href=" + Href);
			}
			return stringBuilder.ToString();
		case ContentType.Html:
			if (!string.IsNullOrEmpty(Href))
			{
				stringBuilder.Append("<a href=\"");
				stringBuilder.Append(SPHttpUtility.HtmlUrlAttributeEncode(Href));
				stringBuilder.Append("\" title=\"");
				stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(text));
				stringBuilder.Append("\">");
				stringBuilder.Append(SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Microsoft.Office.Server.ActivityFeed.Utilities.CropLongString(text, 1000)));
				stringBuilder.Append("</a>");
			}
			else
			{
				stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(text));
			}
			return stringBuilder.ToString();
		default:
			return null;
		}
	}

	/// <summary>Creates a new instance of this Entity object and returns it.</summary>
	public Entity Clone()
	{
		Entity entity = new Entity();
		entity.Email = Email;
		entity.Id = Id;
		entity.AccountName = AccountName;
		entity.Name = Name;
		entity.Type = Type;
		entity.Href = Href;
		entity.Picture = Picture;
		return entity;
	}

	/// <summary>Creates a SyndicationPerson object out of this Entity object and returns it.</summary>
	public SyndicationPerson CreateSyndicationPerson()
	{
		if (string.IsNullOrEmpty(Email) || string.IsNullOrEmpty(Name))
		{
			throw new InvalidEntityException("CreateSyndicationPerson");
		}
		SyndicationPerson syndicationPerson = null;
		if (string.IsNullOrEmpty(Href))
		{
			syndicationPerson = new SyndicationPerson(Email);
			syndicationPerson.Name = Name;
		}
		else
		{
			syndicationPerson = new SyndicationPerson(Email, Name, Href);
		}
		syndicationPerson.ElementExtensions.Add("Id", "AF", Id);
		syndicationPerson.ElementExtensions.Add("AccountName", "AF", AccountName);
		if (!string.IsNullOrEmpty(Picture))
		{
			syndicationPerson.ElementExtensions.Add("Picture", "AF", Picture);
		}
		if (!string.IsNullOrEmpty(Type))
		{
			syndicationPerson.ElementExtensions.Add("Type", "AF", Type);
		}
		return syndicationPerson;
	}

	/// <summary>Creates a new instance of an Entity object.</summary>
	public Entity()
	{
	}
}
