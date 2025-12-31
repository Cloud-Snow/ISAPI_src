using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Fields;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the field control for Rich Image field type.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class BaseRichUrlField : BaseRichField
{
	private BaseRichSelector mylclSelectorControl;

	/// <summary>Gets the selector control used in ControlMode.</summary>
	/// <returns>A BaseRichSelector object.</returns>
	protected virtual BaseRichSelector ChildSelectorControl
	{
		get
		{
			if (mylclSelectorControl == null)
			{
				if (ExpectedEditControlClassType.Equals(typeof(RichImageSelector)))
				{
					mylclSelectorControl = new RichImageSelector();
				}
				else
				{
					mylclSelectorControl = new RichLinkSelector();
				}
				mylclSelectorControl.ID = "DefaultDataHolderSelectorControl";
			}
			return mylclSelectorControl;
		}
	}

	/// <summary>Gets or sets the constraint to enable external URLs in the HTML when validating the value in this field.</summary>
	[Browsable(true)]
	public bool AllowExternalUrls
	{
		get
		{
			return !base.ValidationContext.RestrictUrlsToSiteCollection;
		}
		set
		{
			if (value)
			{
				base.ValidationContext.RestrictUrlsToSiteCollection = false;
				base.ValidationContext.GuidOfThisSiteCollection = Guid.Empty;
			}
			else
			{
				base.ValidationContext.RestrictUrlsToSiteCollection = true;
			}
		}
	}

	public override string Text => ChildSelectorControl.Value.ToString();

	/// <summary>Populates the properties of the child edit control.</summary>
	/// <param name="editControl">The EditControl  to be populated.</param>
	protected override void PopulateEditControlFields(object editControl)
	{
		if (editControl is BaseRichSelector baseRichSelector)
		{
			baseRichSelector.Value = Value as HtmlTagValue;
			if (base.ValidationContext.RestrictUrlsToSiteCollection)
			{
				base.ValidationContext.GuidOfThisSiteCollection = BaseRichField.DefaultValidSiteId(Web.Site);
			}
			baseRichSelector.DefaultAssetLocation = base.DefaultAssetLocation;
			mylclSelectorControl = baseRichSelector;
		}
	}

	/// <summary>Initializes a new instance of the BaseRichUrlField object.</summary>
	protected BaseRichUrlField()
	{
	}
}
