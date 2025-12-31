using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a field that holds a string value.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileBaseTextField : SPMobileBaseFieldControl
{
	private RequiredFieldValidator m_RequiredFieldValidatorControl;

	private SPMobileTextBox m_TextBoxControl;

	/// <summary>Gets or sets the <see cref="T:System.String" /> in the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField.TextBoxControl" />. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the value, in the UI, of the field being rendered.</returns>
	public virtual string Text
	{
		get
		{
			return TextBoxControl.Text;
		}
		set
		{
			TextBoxControl.Text = value;
		}
	}

	/// <summary>Gets or sets the value of the field in the UI. </summary>
	/// <returns>A <see cref="T:System.Object" /> (castable to a <see cref="T:System.String" />) that represents the value of the field in the UI. </returns>
	public override object Value
	{
		get
		{
			return Text;
		}
		set
		{
			Text = Convert.ToString(value, CultureInfo.InvariantCulture);
		}
	}

	/// <summary>Gets an ID that a validation control uses to identify the control whose value it should validate. </summary>
	/// <returns>A <see cref="T:System.String" /> that is used to identify this <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField" /> object for a validation control. </returns>
	protected virtual string ValidationControlId => TextBoxControl.ID;

	/// <summary>Gets a control that verifies that the field has a value if the field is required.</summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.RequiredFieldValidator" /> that verifies that the field has a value when it is required to have one.</returns>
	protected virtual RequiredFieldValidator RequiredFieldValidatorControl
	{
		get
		{
			if (base.Required && m_RequiredFieldValidatorControl == null)
			{
				m_RequiredFieldValidatorControl = new RequiredFieldValidator();
				m_RequiredFieldValidatorControl.ControlToValidate = ValidationControlId;
				m_RequiredFieldValidatorControl.ErrorMessage = SPResource.GetString("MissingRequiredField");
			}
			return m_RequiredFieldValidatorControl;
		}
	}

	/// <summary>Gets the validator control for the field. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldValidator" /> that validates the value of the field.</returns>
	protected virtual SPMobileFieldValidator FieldValidatorControl => null;

	/// <summary>Gets a child textbox in which the field value can be edited in the UI.</summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.TextBox" /> that will contain the value of the field in the UI. </returns>
	protected virtual TextBox TextBoxControl
	{
		get
		{
			if (m_TextBoxControl == null)
			{
				m_TextBoxControl = new SPMobileTextBox();
				m_TextBoxControl.ID = Field.InternalName + "_TextBox";
			}
			return m_TextBoxControl;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		if (!Page.IsPostBack && PageType == PAGETYPE.PAGE_NEWFORM && string.Compare(InternalName, "Title", StringComparison.OrdinalIgnoreCase) == 0)
		{
			string value = SPRequestParameterUtility.GetValue<string>(Context.Request, "Title");
			if (!string.IsNullOrEmpty(value))
			{
				Value = value;
			}
		}
	}

	/// <summary>Returns an empty <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField.TextBoxControl" /> for use on a page for creating new list items. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" />, specifically, a <see cref="T:System.Web.UI.MobileControls.TextBox" />, that renders an empty textbox in which users enter a value for the field when creating a new list item.</returns>
	protected override MobileControl CreateControlForNew()
	{
		if (Field == null)
		{
			return null;
		}
		if (!Page.IsPostBack)
		{
			TextBoxControl.Text = Field.GetFieldValueForEdit(ItemFieldValue);
		}
		return TextBoxControl;
	}

	/// <summary>Returns <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField.TextBoxControl" /> after giving it the field's current value for use on an Edit page. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" />, typically a <see cref="T:System.Web.UI.MobileControls.TextBox" />, that renders the current value of the field on an Edit form. </returns>
	protected override MobileControl CreateControlForEdit()
	{
		MobileControl result = null;
		if (Item != null && Field != null)
		{
			if (NeedEllipsisRendering)
			{
				result = CreateControlForDisplay();
			}
			else
			{
				if (!Page.IsPostBack)
				{
					TextBoxControl.Text = Field.GetFieldValueForEdit(ItemFieldValue);
				}
				result = TextBoxControl;
			}
		}
		return result;
	}

	/// <summary>Creates an array of validator controls that include either or both of <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField.FieldValidatorControl" /> and <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField.RequiredFieldValidatorControl" />, if they exist.</summary>
	/// <returns>An array of <see cref="T:System.Web.UI.MobileControls.BaseValidator" />s that hold 0, 1, or both, of the validators of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField" />.</returns>
	protected override BaseValidator[] CreateValidators()
	{
		if (Field == null || ReadOnly)
		{
			return null;
		}
		ArrayList arrayList = new ArrayList();
		if (RequiredFieldValidatorControl != null)
		{
			arrayList.Add(RequiredFieldValidatorControl);
		}
		if (base.ListDataValidatorControl != null)
		{
			base.ListDataValidatorControl.ControlToValidate = ValidationControlId;
			arrayList.Add(base.ListDataValidatorControl);
		}
		if (base.UniqueFieldValidatorControl != null)
		{
			base.UniqueFieldValidatorControl.ControlToValidate = ValidationControlId;
			arrayList.Add(base.UniqueFieldValidatorControl);
		}
		if (FieldValidatorControl != null)
		{
			arrayList.Add(FieldValidatorControl);
		}
		BaseValidator[] array = null;
		if (arrayList.Count > 0)
		{
			array = new BaseValidator[arrayList.Count];
		}
		int num = 0;
		foreach (BaseValidator item in arrayList)
		{
			array[num++] = item;
		}
		return array;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseTextField" /> class. </summary>
	public SPMobileBaseTextField()
	{
	}
}
