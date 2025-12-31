using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Field control object that you can use to edit data in ImageField type fields.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class RichImageField : BaseRichUrlField
{
	private int displayHeight;

	private int displayWidth;

	private string mylclDefaultAssetImageLocation;

	/// <summary>Default template name for this control.</summary>
	protected override string DefaultTemplateName => "RichImageField";

	/// <summary>Expected subclass of the SPField object in the SPListItem object for the FieldName.</summary>
	protected override Type ExpectedSPFieldClassType => typeof(ImageField);

	/// <summary>The current <see cref="T:Microsoft.SharePoint.Publishing.Fields.ImageFieldValue" /> object in this field control in edit mode.</summary>
	public override object Value
	{
		get
		{
			return ChildSelectorControl.Value;
		}
		set
		{
			ChildSelectorControl.Value = value as ImageFieldValue;
		}
	}

	/// <summary>If this property is set to an integer greater than <paramref name="0" />, the ImageFieldValue.Height property is forced to this value.</summary>
	[Browsable(true)]
	[Category("Rendition Properties")]
	public int DisplayHeight
	{
		get
		{
			return displayHeight;
		}
		set
		{
			displayHeight = value;
		}
	}

	/// <summary>If this property is set to an integer greater than <paramref name="0" />, the ImageFieldValue.Width property is forced to this value.</summary>
	[Browsable(true)]
	[Category("Rendition Properties")]
	public int DisplayWidth
	{
		get
		{
			return displayWidth;
		}
		set
		{
			displayWidth = value;
		}
	}

	[Browsable(true)]
	[Category("Rendition Properties")]
	[DefaultValue(-1)]
	public int RenditionId { get; set; }

	/// <summary>Gets or sets the constraint that allows hyperlinks to be added to the HTML.</summary>
	/// <returns>When this flag is set to False, it does not allow hyperlinks in the HTML.</returns>
	[Browsable(true)]
	public bool AllowHyperlinks
	{
		get
		{
			return base.ValidationContext.AllowHyperlinks;
		}
		set
		{
			base.ValidationContext.AllowHyperlinks = value;
		}
	}

	/// <summary>Gets or sets the URL to a location in this site collection that is added to the top of the "Look In" section of the Asset Picker dialog box when selecting an image source URL. </summary>
	/// <returns>Defaults to String.Empty.</returns>
	[Browsable(true)]
	public string DefaultAssetImageLocation
	{
		get
		{
			return mylclDefaultAssetImageLocation;
		}
		set
		{
			mylclDefaultAssetImageLocation = value;
		}
	}

	/// <summary>Expected class of the child control used in Edit mode with this field control.</summary>
	protected override Type ExpectedEditControlClassType => typeof(RichImageSelector);

	/// <summary>Creates a new instance of a RichImageField control object.</summary>
	public RichImageField()
	{
		RenditionId = -1;
	}

	/// <summary>Validate the content that is posted to this control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		if (base.IsValid && Field is ImageField imageField)
		{
			HtmlValidationContext htmlValidationContext = base.ValidationContext;
			htmlValidationContext.SetDefaultImageValueConstraints();
			ImageFieldValue imageFieldValue = Value as ImageFieldValue;
			if (imageFieldValue == null)
			{
				imageFieldValue = new ImageFieldValue();
			}
			bool tagsWereDropped = false;
			bool urlsWereDropped = false;
			ImageFieldValue imageFieldValue2 = htmlValidationContext.ValidateImageValue(imageFieldValue, out tagsWereDropped, out urlsWereDropped);
			if (tagsWereDropped || urlsWereDropped)
			{
				base.IsValid = false;
				base.ErrorMessage = htmlValidationContext.AllowedTagsImageSettingsMessage;
			}
			else if (string.IsNullOrEmpty(imageFieldValue2.ToString()) && imageField.Required)
			{
				base.IsValid = false;
				base.ErrorMessage = Resources.GetString("FieldControlsValidationRequiredContent");
			}
			else
			{
				base.IsValid = true;
				base.ErrorMessage = string.Empty;
			}
			if (!base.IsValid)
			{
				ULS.SendTraceTag(926442344u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "{0} OSafe validation failed by dropping tags[{1}] or urls[{2}] or emptyRequiredValue[{3}]. TagSettings[{4}] URLSettings[{5}].", base.tracingIdentifier, tagsWereDropped.ToString(CultureInfo.InvariantCulture), urlsWereDropped.ToString(CultureInfo.InvariantCulture), (string.IsNullOrEmpty(imageFieldValue2.ToString()) && imageField.Required).ToString(CultureInfo.InvariantCulture), htmlValidationContext.AllowedTagsSettingsMessage, HtmlValidationContext.ValidSiteSettingMessage);
			}
		}
	}

	/// <summary>Populate the properties of the child edit control, often based on the SPField schema or the properties of this control.</summary>
	/// <param name="editControl">EditControl to be populated.</param>
	protected override void PopulateEditControlFields(object editControl)
	{
		RichImageSelector richImageSelector = editControl as RichImageSelector;
		richImageSelector.Field = this;
		if (richImageSelector != null)
		{
			richImageSelector.DefaultAssetImageLocation = DefaultAssetImageLocation;
		}
		base.PopulateEditControlFields((object)richImageSelector);
	}
}
