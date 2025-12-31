using System;
using System.Drawing;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a field that links to a file on a form page (not a list view page) in a document library. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class FileField : BaseFieldControl
{
	private HtmlInputFile fileControl;

	private TextBox textBox;

	private string m_cssClass;

	/// <summary>Gets or sets the name of the file. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the file.</returns>
	public virtual string Text
	{
		get
		{
			if (base.ControlMode == SPControlMode.Display)
			{
				return (string)ItemFieldValue;
			}
			EnsureChildControls();
			if (base.ControlMode == SPControlMode.New && !base.ItemContext.FormContext.IsFolder)
			{
				return fileControl.Value;
			}
			if (textBox == null)
			{
				return string.Empty;
			}
			return textBox.Text.Trim();
		}
		set
		{
			EnsureChildControls();
			if ((base.ControlMode != SPControlMode.New || base.ItemContext.FormContext.IsFolder) && !string.IsNullOrEmpty(value))
			{
				textBox.Text = value.Trim();
			}
		}
	}

	/// <summary>Gets or sets the file name in the UI. </summary>
	/// <returns>A <see cref="T:System.String" /> (cast as an <see cref="T:System.Object" />) that represents the file name.</returns>
	public override object Value
	{
		get
		{
			string text = null;
			string text2 = (string)ItemFieldValue;
			if (!base.ItemContext.FormContext.IsFolder && !string.IsNullOrEmpty(text2))
			{
				int num = text2.LastIndexOf('.');
				if (num > 0)
				{
					text = text2.Substring(num);
				}
			}
			if (string.IsNullOrEmpty(text))
			{
				return Text;
			}
			return Text + text;
		}
		set
		{
			string text = (string)value;
			if (!base.ItemContext.FormContext.IsFolder && !string.IsNullOrEmpty(text))
			{
				int num = text.LastIndexOf('.');
				if (num > 0)
				{
					Text = text.Substring(0, num);
				}
				else
				{
					Text = text;
				}
			}
			else
			{
				Text = text;
			}
		}
	}

	/// <summary>Gets or sets the styling class in a cascading style sheet (CSS) file that controls the font family, font size, and possibly other aspects of how the field is rendered. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the CSS class. </returns>
	public override string CssClass
	{
		get
		{
			if (m_cssClass == null)
			{
				if (base.ItemContext.FormContext.IsFolder && !base.IsInInlineEditMode)
				{
					m_cssClass = "ms-long";
				}
				else
				{
					m_cssClass = "ms-input";
				}
			}
			return m_cssClass;
		}
		set
		{
			m_cssClass = value;
		}
	}

	/// <summary>Gets the name of the default rendering template on forms when the control mode is <see cref="F:Microsoft.SharePoint.WebControls.SPControlMode.New" />. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template. </returns>
	protected override string DefaultTemplateName => "FileFieldNew";

	/// <summary>Gets the name of the default alternate rendering template used when the control mode is not <see cref="F:Microsoft.SharePoint.WebControls.SPControlMode.New" />. </summary>
	/// <returns>A <see cref="T:System.String" /> that names a rendering template. </returns>
	protected override string DefaultAlternateTemplateName => "FileFieldEdit";

	/// <summary>Gets or sets a value that indicates whether the field is visible. </summary>
	/// <returns>true if the field is visible; otherwise, false. </returns>
	public override bool Visible
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (!base.ItemContext.FormContext.IsFolder && base.List != null && base.List.BaseType != SPBaseType.DocumentLibrary)
			{
				return false;
			}
			return base.Visible;
		}
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		set
		{
			base.Visible = value;
		}
	}

	/// <summary>Gets the template that renders the field label in the current context. </summary>
	/// <returns>A <see cref="T:System.Web.UI.ITemplate" /> that renders the control.</returns>
	protected override ITemplate ControlTemplate
	{
		get
		{
			if (base.ControlMode == SPControlMode.New && !base.ItemContext.FormContext.IsFolder)
			{
				return base.Template;
			}
			return base.AlternateTemplate;
		}
	}

	/// <summary>Updates the underlying value of the field (the file name) to the latest user-set value. </summary>
	public override void UpdateFieldValueInItem()
	{
		if (base.ControlMode == SPControlMode.Edit)
		{
			Validate();
			if (base.IsValid)
			{
				base.UpdateFieldValueInItem();
			}
		}
	}

	/// <summary>Verifies that <see cref="P:Microsoft.SharePoint.WebControls.FileField.Text" /> is a valid file name. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		if (base.ControlMode == SPControlMode.Display || !base.IsValid || !Visible)
		{
			return;
		}
		base.Validate();
		if ((base.ControlMode != SPControlMode.New || base.ItemContext.FormContext.IsFolder) && !string.IsNullOrEmpty(Text))
		{
			if (!SPUrlUtility.IsLegalFileName(Text))
			{
				base.ErrorMessage = SPResource.GetString("InvalidFileOrFolderName", Text);
				base.IsValid = false;
			}
			else if (SPUtility.EndsWithAspNetSuffix(Text))
			{
				base.ErrorMessage = SPResource.GetString("NoAspNetSuffix", Text);
				base.IsValid = false;
			}
		}
	}

	/// <summary>Gives focus to the <see cref="T:Microsoft.SharePoint.WebControls.FileField" /> field. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Focus()
	{
		if (base.InDesign)
		{
			return;
		}
		EnsureChildControls();
		if (base.ControlMode == SPControlMode.New && !base.ItemContext.FormContext.IsFolder)
		{
			if (fileControl != null)
			{
				fileControl.Focus();
			}
		}
		else if (textBox != null)
		{
			textBox.Focus();
		}
	}

	/// <summary>Creates <see cref="T:System.Web.UI.WebControls.Literal" /> controls as children. </summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void CreateChildControls()
	{
		if (base.IsFieldValueCached)
		{
			base.CreateChildControls();
		}
		else
		{
			if (!base.ItemContext.FormContext.IsFolder && base.List != null && base.List.BaseType != SPBaseType.DocumentLibrary)
			{
				return;
			}
			SPFieldFile sPFieldFile = (SPFieldFile)Field;
			if (sPFieldFile == null)
			{
				return;
			}
			base.CreateChildControls();
			if (base.ControlMode == SPControlMode.Display)
			{
				return;
			}
			if (base.ControlMode == SPControlMode.New && !base.ItemContext.FormContext.IsFolder)
			{
				fileControl = (HtmlInputFile)TemplateContainer.FindControl("onetidIOFile");
				if (fileControl == null)
				{
					throw new ArgumentException(SPResource.GetString("InvalidControlTemplate", "FileFieldNew"));
				}
				fileControl.Attributes["Title"] = SPHttpUtility.HtmlEncode(sPFieldFile.Title);
				string urlToEncode = Web.Url + "/_vti_bin/shtml.dll/" + base.List.Forms[PAGETYPE.PAGE_NEWFORM].Url;
				Literal literal = (Literal)TemplateContainer.FindControl("PostURL");
				if (literal == null)
				{
					throw new ArgumentException(SPResource.GetString("InvalidControlTemplate", "FileFieldNew"));
				}
				literal.Text = SPHttpUtility.HtmlEncode(SPHttpUtility.UrlKeyValueEncode(SPHttpUtility.UrlPathEncode(urlToEncode, allowHashParameter: true)));
				Literal literal2 = (Literal)TemplateContainer.FindControl("ConfirmationURL");
				if (literal2 == null)
				{
					throw new ArgumentException(SPResource.GetString("InvalidControlTemplate", "FileFieldNew"));
				}
				literal2.Text = SPHttpUtility.HtmlEncode(SPHttpUtility.UrlPathEncode(base.RedirectUrl, allowHashParameter: true));
				Literal literal3 = (Literal)TemplateContainer.FindControl("destination");
				if (literal2 == null)
				{
					throw new ArgumentException(SPResource.GetString("InvalidControlTemplate", "FileFieldNew"));
				}
				string text = SPRequestParameterUtility.GetValue<string>(Context.Request, "RootFolder");
				if (string.IsNullOrEmpty(text))
				{
					text = base.List.RootFolder.ServerRelativeUrl;
				}
				literal3.Text = SPHttpUtility.HtmlEncode(text);
			}
			else
			{
				textBox = (TextBox)TemplateContainer.FindControl("FileFieldEdit");
				if (textBox == null)
				{
					throw new ArgumentException(SPResource.GetString("InvalidControlTemplate", "FileFieldEdit"));
				}
				textBox.ID = "onetidIOFile";
				textBox.TabIndex = TabIndex;
				textBox.CssClass = CssClass;
				if (string.IsNullOrEmpty(textBox.ToolTip))
				{
					textBox.ToolTip = base.FieldTitle;
				}
				textBox.MaxLength = SPGlobal.iMaxLengthOfFileNameNoSuffix;
				textBox.Attributes["Size"] = "35";
				if (DisplaySize > 0)
				{
					textBox.Attributes["Size"] = Convert.ToString(DisplaySize, CultureInfo.InvariantCulture);
				}
				if (!base.ItemContext.FormContext.IsFolder)
				{
					string text2 = null;
					string text3 = (string)ItemFieldValue;
					if (!string.IsNullOrEmpty(text3))
					{
						int num = text3.LastIndexOf('.');
						if (num > 0)
						{
							text2 = text3.Substring(num);
							Literal literal4 = (Literal)TemplateContainer.FindControl("FileExtension");
							if (literal4 != null)
							{
								literal4.Text = SPHttpUtility.HtmlEncode(text2);
							}
						}
					}
				}
			}
			if (Field.Required && (base.ControlMode == SPControlMode.Edit || base.ItemContext.FormContext.IsFolder))
			{
				RequiredFieldValidator requiredFieldValidator = new RequiredFieldValidator();
				requiredFieldValidator.ControlToValidate = textBox.ID;
				requiredFieldValidator.Display = ValidatorDisplay.Dynamic;
				requiredFieldValidator.ForeColor = Color.Empty;
				requiredFieldValidator.CssClass = "ms-formvalidation";
				string valueToEncode = SPResource.GetString("MissingRequiredField");
				requiredFieldValidator.ErrorMessage = "<span role=\"alert\" >" + SPHttpUtility.HtmlEncode(valueToEncode) + "</span><br/>";
				requiredFieldValidator.SetFocusOnError = true;
				requiredFieldValidator.EnableClientScript = false;
				TemplateContainer.Controls.Add(requiredFieldValidator);
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.FileField" /> class. </summary>
	public FileField()
	{
	}
}
