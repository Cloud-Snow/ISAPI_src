using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Field control used for editing data in fields of the LinkField type.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class RichLinkField : BaseRichUrlField
{
	/// <summary>Default template name for this control.</summary>
	protected override string DefaultTemplateName => "RichLinkField";

	/// <summary>Expected subclass of SPField object in the SPListItem object for the FieldName.</summary>
	protected override Type ExpectedSPFieldClassType => typeof(LinkField);

	/// <summary>Current LinkFieldValue in this field control while in Edit mode.</summary>
	public override object Value
	{
		get
		{
			return ChildSelectorControl.Value;
		}
		set
		{
			ChildSelectorControl.Value = value as LinkFieldValue;
		}
	}

	/// <summary>Expected class of the child control used in Edit mode with this field control.</summary>
	protected override Type ExpectedEditControlClassType => typeof(RichLinkSelector);

	/// <summary>Creates a new instance of a RichLinkField control object.</summary>
	public RichLinkField()
	{
	}

	/// <summary>Validate the content posted to this control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		if (base.IsValid && Field is LinkField linkField)
		{
			HtmlValidationContext htmlValidationContext = base.ValidationContext;
			htmlValidationContext.SetDefaultLinkValueConstraints();
			LinkFieldValue linkFieldValue = Value as LinkFieldValue;
			if (linkFieldValue == null)
			{
				linkFieldValue = new LinkFieldValue();
			}
			bool tagsWereDropped = false;
			bool urlsWereDropped = false;
			LinkFieldValue linkFieldValue2 = htmlValidationContext.ValidateLinkValue(linkFieldValue, out tagsWereDropped, out urlsWereDropped);
			if (tagsWereDropped || urlsWereDropped)
			{
				base.IsValid = false;
				base.ErrorMessage = htmlValidationContext.AllowedTagsLinkSettingsMessage;
			}
			else if (string.IsNullOrEmpty(linkFieldValue2.ToString()) && linkField.Required)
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
				ULS.SendTraceTag(926442345u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "{0} OSafe validation failed by dropping tags[{1}] or urls[{2}] or emptyRequiredValue[{3}]. TagSettings[{4}] URLSettings[{5}].", base.tracingIdentifier, tagsWereDropped.ToString(CultureInfo.InvariantCulture), urlsWereDropped.ToString(CultureInfo.InvariantCulture), (string.IsNullOrEmpty(linkFieldValue2.ToString()) && linkField.Required).ToString(CultureInfo.InvariantCulture), htmlValidationContext.AllowedTagsSettingsMessage, HtmlValidationContext.ValidSiteSettingMessage);
			}
		}
	}
}
