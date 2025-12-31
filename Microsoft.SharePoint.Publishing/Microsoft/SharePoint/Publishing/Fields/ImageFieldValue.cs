using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>A field value class for an <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageField" /> object that represents an IMG tag and specific key attributes for that tag.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ImageFieldValue : HtmlTagValue
{
	/// <summary>Gets or sets the URL of the image for this <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> object.</summary>
	/// <returns>The URL of the image for this ImageFieldValue object. Default is an empty string, which means that the entire value is considered empty.The value of this property is the <paramref name="src" /> attribute of the &lt;IMG&gt; tag in the ToString output.</returns>
	public string ImageUrl
	{
		get
		{
			return base[HtmlTextWriterAttribute.Src];
		}
		set
		{
			base[HtmlTextWriterAttribute.Src] = value;
		}
	}

	/// <summary>Gets or sets the URL for the optional hyperlink on this image.</summary>
	/// <returns>The URL for a hyperlink around this image.Default is an empty string, which means that the image has no hyperlink &lt;A&gt; tag.</returns>
	public string Hyperlink
	{
		get
		{
			return base[HtmlTextWriterAttribute.Href];
		}
		set
		{
			base[HtmlTextWriterAttribute.Href] = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that determines whether to open an image hyperlink URL in a new window when the link is clicked.</summary>
	/// <returns>A Boolean value that determines whether any image hyperlink URL opens in a new window.If set to True, any image hyperlink URL opens in a new window. Otherwise, set to False.Default is False.</returns>
	public bool OpenHyperlinkInNewWindow
	{
		get
		{
			return !string.IsNullOrEmpty(base[HtmlTextWriterAttribute.Target]);
		}
		set
		{
			base[HtmlTextWriterAttribute.Target] = (value ? "_blank" : string.Empty);
		}
	}

	/// <summary>Gets or sets the alignment of the Image object in relation to other elements on the Web page.</summary>
	/// <returns>The alignment of the Image in relation to other elements on the Web page.Default is an empty string.</returns>
	public string Alignment
	{
		get
		{
			return base[HtmlTextWriterAttribute.Align];
		}
		set
		{
			base[HtmlTextWriterAttribute.Align] = value;
		}
	}

	/// <summary>Gets or sets the alternate text that appears as an image tooltip or when the image is unavailable.</summary>
	/// <returns>Default is an empty string.</returns>
	public string AlternateText
	{
		get
		{
			return base[HtmlTextWriterAttribute.Alt];
		}
		set
		{
			base[HtmlTextWriterAttribute.Alt] = value;
		}
	}

	/// <summary>Gets or sets the width of the border around the image.</summary>
	/// <returns>The width of the border around the image. The default is 0.</returns>
	public int BorderWidth
	{
		get
		{
			return Serializer.Int32FromString(base[HtmlTextWriterAttribute.Border]);
		}
		set
		{
			string value2 = Serializer.Int32ToString(value, 0);
			base[HtmlTextWriterAttribute.Border] = value2;
		}
	}

	/// <summary>Gets or sets the explicit height, in pixels, used to allow a Web browser to scale the image. </summary>
	/// <returns>Default is 0.</returns>
	public int Height
	{
		get
		{
			return Serializer.Int32FromString(base[HtmlTextWriterAttribute.Height]);
		}
		set
		{
			base[HtmlTextWriterAttribute.Height] = Serializer.Int32ToString(value, 1);
		}
	}

	/// <summary>Gets or sets the horizontal spacing, in pixels, on the right and left side of the image.</summary>
	/// <returns>The horizontal spacing on the left and right, in pixels. Default is 0.</returns>
	public int HorizontalSpacing
	{
		get
		{
			return Serializer.Int32FromString(base["HSpace"]);
		}
		set
		{
			base["HSpace"] = Serializer.Int32ToString(value, 0);
		}
	}

	/// <summary>Gets or sets the vertical spacing, in pixels, on the top and bottom of the image.</summary>
	/// <returns>The vertical spacing on the top and bottom of the image, in pixels. Default is 0.</returns>
	public int VerticalSpacing
	{
		get
		{
			return Serializer.Int32FromString(base["VSpace"]);
		}
		set
		{
			base["VSpace"] = Serializer.Int32ToString(value, 0);
		}
	}

	/// <summary>Gets or sets the explicit width, in pixels, that can be used to allow a Web browser to scale the image.</summary>
	/// <returns>The explicit width in pixels used to allow a Web browser to scale the image. Default is 0.</returns>
	public int Width
	{
		get
		{
			return Serializer.Int32FromString(base[HtmlTextWriterAttribute.Width]);
		}
		set
		{
			base[HtmlTextWriterAttribute.Width] = Serializer.Int32ToString(value, 1);
		}
	}

	/// <summary>Constructs a new empty instance of a <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> object.</summary>
	public ImageFieldValue()
		: base(HtmlTextWriterTag.Img)
	{
	}

	/// <summary>Constructs a new instance of a <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> object using an &lt;IMG&gt; tag in the <paramref name="inputHTML" /> parameter.</summary>
	/// <param name="inputHtml">HTML string containing an &lt;IMG&gt; tag with a src attribute. Optionally includes other recognized attributes.</param>
	public ImageFieldValue(string inputHtml)
		: base(inputHtml, HtmlTextWriterTag.Img)
	{
	}

	private void UpdateStyleProperty()
	{
		string text = string.Format(CultureInfo.InvariantCulture, "BORDER: {0}px solid; ", new object[1] { base[HtmlTextWriterAttribute.Border] });
		if ((SPContext.Current == null || SPContext.Current.Web.UIVersion >= 4) && (HorizontalSpacing > 0 || VerticalSpacing > 0))
		{
			string text2 = string.Format(CultureInfo.InvariantCulture, "MARGIN: {0}px {1}px; ", new object[2]
			{
				base["VSpace"],
				base["HSpace"]
			});
			text += text2;
		}
		base[HtmlTextWriterAttribute.Style] = text;
	}

	internal override HtmlControl getHtmlControl()
	{
		UpdateStyleProperty();
		if (!string.IsNullOrEmpty(Hyperlink))
		{
			HtmlControl htmlControl = new HtmlGenericControl(HtmlTextWriterTag.A.ToString());
			htmlControl.Controls.Add(base.getHtmlControl());
			htmlControl.Attributes[HtmlTextWriterAttribute.Href.ToString()] = Hyperlink;
			htmlControl.Attributes[HtmlTextWriterAttribute.Target.ToString()] = base[HtmlTextWriterAttribute.Target];
			return htmlControl;
		}
		return base.getHtmlControl();
	}

	/// <summary>Returns an HTML string with an &lt;IMG&gt; tag with properties as they are currently set in this object.</summary>
	/// <returns>An HTML string with an &lt;IMG&gt; tag with properties as they are currently set in this object.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		if (string.IsNullOrEmpty(ImageUrl))
		{
			return string.Empty;
		}
		UpdateStyleProperty();
		if (string.IsNullOrEmpty(Hyperlink))
		{
			return base.ToString();
		}
		HtmlTagValue htmlTagValue = new HtmlTagValue(HtmlTextWriterTag.A);
		htmlTagValue[HtmlTextWriterAttribute.Href] = Hyperlink;
		htmlTagValue[HtmlTextWriterAttribute.Target] = base[HtmlTextWriterAttribute.Target];
		string innerText = base.ToString();
		return htmlTagValue.ToStringInternal(innerText);
	}
}
