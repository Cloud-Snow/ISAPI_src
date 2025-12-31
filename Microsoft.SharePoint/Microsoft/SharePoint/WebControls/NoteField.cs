using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a field on a form page (not a list view page) as a text box for recording notes with multiple lines. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class NoteField : BaseTextField
{
	/// <summary>Gets the name of the default rendering template for <see cref="T:Microsoft.SharePoint.WebControls.NoteField" /> controls. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template in an .ascx file in the folder C:\program files\common files\microsoft shared\web server extensions\12\template\controltemplates. </returns>
	protected override string DefaultTemplateName => "NoteField";

	/// <summary>Gets or sets a value that indicates whether the note field is visible on the current page.</summary>
	/// <returns>true if the field is visible; otherwise, false. </returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (!base.IsFieldValueCached && base.ControlMode == SPControlMode.Display)
			{
				SPFieldMultiLineText sPFieldMultiLineText = (SPFieldMultiLineText)Field;
				if (sPFieldMultiLineText != null && sPFieldMultiLineText.AppendOnly && base.List != null && base.List.EnableVersioning)
				{
					return false;
				}
			}
			return base.Visible;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Creates the child multiline text box control of the <see cref="T:Microsoft.SharePoint.WebControls.NoteField" /> control.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (base.IsFieldValueCached)
		{
			base.CreateChildControls();
			return;
		}
		SPFieldMultiLineText sPFieldMultiLineText = (SPFieldMultiLineText)Field;
		if (sPFieldMultiLineText == null)
		{
			return;
		}
		base.CreateChildControls();
		if (base.ControlMode != SPControlMode.Display && base.HandleTextField)
		{
			textBox.Rows = sPFieldMultiLineText.NumberOfLines;
			if (DisplaySize > 0)
			{
				textBox.CssClass = "ms-input";
				textBox.Columns = DisplaySize;
			}
			if (!string.IsNullOrEmpty(sPFieldMultiLineText.Direction))
			{
				textBox.Attributes["dir"] = SPHttpUtility.HtmlEncode(sPFieldMultiLineText.Direction);
			}
		}
	}

	/// <summary>Represents the method that handles the <see cref="E:System.Web.UI.Control.PreRender" /> event of a <see cref="T:Microsoft.SharePoint.WebControls.FieldMetadata" /> object. </summary>
	/// <param name="e">An <see cref="T:System.EventArgs" /> that contains the event data. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (base.IsFieldValueCached)
		{
			base.OnPreRender(e);
			return;
		}
		SPFieldMultiLineText sPFieldMultiLineText = (SPFieldMultiLineText)Field;
		if (sPFieldMultiLineText != null)
		{
			base.OnPreRender(e);
			if (!Page.IsPostBack && base.ControlMode != SPControlMode.Display && sPFieldMultiLineText.AppendOnly && base.List != null && base.List.EnableVersioning)
			{
				Text = string.Empty;
			}
		}
	}

	/// <summary>Verifies that the value of <see cref="P:Microsoft.SharePoint.WebControls.NoteField.Value" /> meets all restrictions on field content such as length, format, and data type.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		if (base.ControlMode != SPControlMode.Display && base.IsValid)
		{
			base.Validate();
			if (Field != null && !((SPFieldMultiLineText)Field).UnlimitedLengthInDocumentLibrary && SPUtility.InvalidLengthForDocumentLibrary(base.List, Text))
			{
				base.ErrorMessage = SPResource.GetString("InputLengthGreaterThanMaxLength", 255L);
				base.IsValid = false;
			}
		}
	}

	/// <summary>Renders the field for noneditable display. </summary>
	/// <param name="output">The object that writes the HTML that is to be rendered.</param>
	protected override void RenderFieldForDisplay(HtmlTextWriter output)
	{
		SPFieldMultiLineText sPFieldMultiLineText = (SPFieldMultiLineText)Field;
		if (sPFieldMultiLineText == null || !sPFieldMultiLineText.AppendOnly || base.List == null || !base.List.EnableVersioning)
		{
			base.RenderFieldForDisplay(output);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.NoteField" /> class. </summary>
	public NoteField()
	{
	}
}
