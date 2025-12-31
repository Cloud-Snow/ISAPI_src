using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a field on a form page (not a list view page) as a single check box. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class BooleanField : BaseFieldControl
{
	private CheckBox m_checkboxControl;

	/// <summary>Gets or sets the status of the child check box of the <see cref="T:Microsoft.SharePoint.WebControls.BooleanField" /> control.</summary>
	/// <returns>A <see cref="T:System.Boolean" /> (that has been cast to <see cref="T:System.Object" />) that represents the selected or cleared state of the child check box of the <see cref="T:Microsoft.SharePoint.WebControls.BooleanField" /> control. </returns>
	public override object Value
	{
		get
		{
			EnsureChildControls();
			if (base.ControlMode == SPControlMode.Display)
			{
				SPFieldBoolean sPFieldBoolean = (SPFieldBoolean)Field;
				return sPFieldBoolean.DefaultValue == "1";
			}
			if (m_checkboxControl.Checked)
			{
				return true;
			}
			return false;
		}
		set
		{
			if (value != null)
			{
				EnsureChildControls();
				if (value is bool)
				{
					m_checkboxControl.Checked = (bool)value;
				}
				else
				{
					m_checkboxControl.Checked = (bool)Field.GetFieldValue(value as string);
				}
			}
		}
	}

	/// <summary>Gets the name of the default rendering template for <see cref="T:Microsoft.SharePoint.WebControls.BooleanField" /> controls. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file in the folder C:\program files\common files\microsoft shared\web server extensions\12\template\controltemplates. </returns>
	protected override string DefaultTemplateName => "BooleanField";

	/// <summary>Gives focus to the <see cref="T:Microsoft.SharePoint.WebControls.BooleanField" /> control. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Focus()
	{
		if (!base.InDesign)
		{
			EnsureChildControls();
			if (m_checkboxControl != null)
			{
				m_checkboxControl.Focus();
			}
		}
	}

	/// <summary>Creates the child check box control of the <see cref="T:Microsoft.SharePoint.WebControls.BooleanField" /> control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (base.IsFieldValueCached)
		{
			base.CreateChildControls();
			return;
		}
		SPField field = Field;
		if (field == null)
		{
			return;
		}
		base.CreateChildControls();
		if (base.ControlMode != SPControlMode.Display)
		{
			m_checkboxControl = (CheckBox)TemplateContainer.FindControl("BooleanField");
			if (m_checkboxControl == null)
			{
				throw new ArgumentException(SPResource.GetString("InvalidControlTemplate", "BooleanField"));
			}
			m_checkboxControl.TabIndex = TabIndex;
		}
	}

	internal void SetFirstFieldForNextPage()
	{
		EnsureChildControls();
		SPFieldBoolean sPFieldBoolean = (SPFieldBoolean)Field;
		if (sPFieldBoolean == null)
		{
			return;
		}
		if (m_checkboxControl.Checked)
		{
			if (sPFieldBoolean.JumpToYesField != null)
			{
				base.ItemContext.FormContext.NextFieldName = sPFieldBoolean.JumpToYesField;
			}
		}
		else if (sPFieldBoolean.JumpToNoField != null)
		{
			base.ItemContext.FormContext.NextFieldName = sPFieldBoolean.JumpToNoField;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.BooleanField" /> class. </summary>
	public BooleanField()
	{
	}
}
