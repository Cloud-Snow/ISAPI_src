using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.DocumentManagement.MetadataNavigation;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.WebControls;

[ParseChildren(true)]
[PersistChildren(false)]
public class KeyFilterCompositeField : FieldMetadata
{
	private HtmlImage imageFilterActive;

	private HtmlImage imageFilterInactive;

	private DropDownList rangeFilterValueOperatorSelector;

	private BaseFieldControl filterFieldControl;

	private bool visible = true;

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	protected override string DefaultTemplateName
	{
		get
		{
			if (SimpleItemForm.IsFieldTypeRangeCapable(Field.Type))
			{
				return "KeyFiltersCompositeFieldRangeCapable";
			}
			if (Field.Type == SPFieldType.User)
			{
				return "KeyFiltersCompositeFieldUser";
			}
			return "KeyFiltersCompositeFieldDefault";
		}
	}

	/// <summary>true if the <see cref="T:Microsoft.Office.Server.WebControls.KeyFilterCompositeField" /> object is visible; otherwise, false.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.Boolean" />
	/// .</returns>
	public override bool Visible
	{
		[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		get
		{
			return visible;
		}
		[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
		[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
		set
		{
			visible = value;
		}
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		if (Field != null)
		{
			imageFilterActive = TemplateContainer.FindControl("FilterActiveIndicatorIcon") as HtmlImage;
			imageFilterInactive = TemplateContainer.FindControl("FilterInactiveIndicatorIcon") as HtmlImage;
			rangeFilterValueOperatorSelector = TemplateContainer.FindControl("FilterValueOperatorControl") as DropDownList;
			filterFieldControl = TemplateContainer.FindControl("FilterValueControl") as BaseFieldControl;
			RegisterRangeOperatorSelector();
		}
	}

	private void RegisterRangeOperatorSelector()
	{
		if (MetadataNavigationContext.Current != null && MetadataNavigationContext.Current.KeyFiltersControl != null && rangeFilterValueOperatorSelector != null && Field != null && !string.IsNullOrEmpty(Field.InternalName))
		{
			MetadataNavigationContext.Current.KeyFiltersControl.RegisterRangeOperatorControl(Field.InternalName, Field.Type, rangeFilterValueOperatorSelector);
		}
	}

	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		bool filterImageState = filterFieldControl != null && filterFieldControl.Value != null && null != KeyFiltersControl.GetFieldControlValueQueryClause(filterFieldControl);
		SetFilterImageState(filterImageState);
	}

	private void SetFilterImageState(bool filterIsActive)
	{
		if (imageFilterActive != null)
		{
			imageFilterActive.Visible = filterIsActive;
		}
		if (imageFilterInactive != null)
		{
			imageFilterInactive.Visible = !filterIsActive;
		}
	}

	/// <summary>Constructs an instance of a <see cref="T:Microsoft.Office.Server.WebControls.KeyFilterCompositeField" /> object.</summary>
	public KeyFilterCompositeField()
	{
	}
}
