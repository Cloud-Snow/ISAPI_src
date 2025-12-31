using System;
using System.Collections.ObjectModel;
using System.Security.Permissions;
using System.Text;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents a control whose data items are single lines of text specifying layout variations.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class LayoutVariationsFieldControl : BaseFieldControl
{
	private GroupedItemPicker layoutVarLabelsPicker;

	private bool initialSelectionPopulated;

	/// <summary>Gets or sets a string that describes the internal format and data type of the field value.</summary>
	public override object Value
	{
		get
		{
			EnsureChildControls();
			StringBuilder stringBuilder = new StringBuilder(255);
			foreach (string selectedId in layoutVarLabelsPicker.SelectedIds)
			{
				if (stringBuilder.Length > 0)
				{
					stringBuilder.Append(", ");
				}
				stringBuilder.Append(selectedId);
			}
			return stringBuilder.ToString();
		}
		set
		{
			CommonUtilities.ConfirmNotNull(value, "value");
			EnsureChildControls();
			if (!initialSelectionPopulated)
			{
				string[] array = ((string)value).Split(',');
				string[] array2 = array;
				foreach (string text in array2)
				{
					string text2 = text.Trim();
					layoutVarLabelsPicker.AddInitialSelection(text2, text2);
				}
				initialSelectionPopulated = true;
			}
		}
	}

	/// <summary>Gets the default template name for this control.</summary>
	protected override string DefaultTemplateName => "LayoutVariationsField";

	/// <summary>Creates child controls for this control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (Field == null)
		{
			return;
		}
		base.CreateChildControls();
		if (base.ControlMode == SPControlMode.Display)
		{
			return;
		}
		layoutVarLabelsPicker = (GroupedItemPicker)TemplateContainer.FindControl("layoutVarLabelsPicker");
		if (layoutVarLabelsPicker == null)
		{
			return;
		}
		ReadOnlyCollection<VariationLabel> labels = null;
		Guid siteID = SPContext.Current.Site.ID;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite site = new SPSite(siteID);
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(site);
			labels = variationSettings.Labels;
		});
		if (labels == null)
		{
			return;
		}
		foreach (VariationLabel item in labels)
		{
			layoutVarLabelsPicker.AddChoice(item.Title, item.Title, item.Title, Resources.GetString("GroupItemPickerGroupAll"));
		}
	}

	/// <summary>Constructs a new instance of a <see cref="T:Microsoft.SharePoint.Publishing.WebControls.LayoutVariationsFieldControl" /> object.</summary>
	public LayoutVariationsFieldControl()
	{
	}
}
