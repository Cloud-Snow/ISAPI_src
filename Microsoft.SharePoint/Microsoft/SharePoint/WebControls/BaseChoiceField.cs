using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Provides core functionality for controls that render fields (on form pages, but not on list view pages) whose value is usually selected by users from a set of options, such as a drop-down list, a set of option buttons, or a set of check boxes. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class BaseChoiceField : BaseFieldControl
{
	private TextBox m_fillInTextBoxControl;

	private int m_numberOfChoices = -1;

	private string m_fillInOptionText;

	/// <summary>Gets the child text box control in which a user types a custom value. </summary>
	/// <returns>A <see cref="T:System.Web.UI.WebControls.TextBox" /> control that is a child of the <see cref="T:Microsoft.SharePoint.WebControls.BaseChoiceField" /> control and that can be used by a site visitor to enter a custom value for the field.</returns>
	protected TextBox FillInTextBoxControl
	{
		get
		{
			if (m_fillInTextBoxControl == null && Field != null)
			{
				m_fillInTextBoxControl = new TextBox();
				m_fillInTextBoxControl.MaxLength = 255;
				m_fillInTextBoxControl.TabIndex = -1;
				m_fillInTextBoxControl.ToolTip = SPResource.GetString("FillInOptionTextTooltip", base.FieldTitle, FillInOptionText);
				if (!string.IsNullOrEmpty(Field.IMEMode))
				{
					m_fillInTextBoxControl.Style.Add("ime-mode", Field.IMEMode);
				}
			}
			return m_fillInTextBoxControl;
		}
	}

	/// <summary>Gets the number of possible values from which the user can choose a value for the field.</summary>
	/// <returns>An <see cref="T:System.Int32" /> representing the number of possible values from which the user can choose.</returns>
	protected int NumberOfChoices
	{
		get
		{
			if (m_numberOfChoices < 0)
			{
				SPFieldMultiChoice sPFieldMultiChoice = (SPFieldMultiChoice)Field;
				if (sPFieldMultiChoice != null)
				{
					m_numberOfChoices = sPFieldMultiChoice.Choices.Count;
				}
			}
			return m_numberOfChoices;
		}
	}

	/// <summary>Gets or sets the initial text that users see in the text box for the field control before it has been set to a real value for the first time.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the content of the fill-in text box of the control before the field has been set to a meaningful value. The default is "Specify your own value:"</returns>
	protected virtual string FillInOptionText
	{
		get
		{
			if (m_fillInOptionText == null || m_fillInOptionText.Length == 0)
			{
				m_fillInOptionText = SPResource.GetString("ChoiceFieldFillInChoiceText");
			}
			return m_fillInOptionText;
		}
		set
		{
			m_fillInOptionText = value;
		}
	}

	/// <summary>Verifies that the value of <see cref="P:Microsoft.SharePoint.WebControls.BaseFieldControl.Value" /> meets all restrictions on field content such as length, format, and data type</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Validate()
	{
		if (base.ControlMode != SPControlMode.Display && base.IsValid)
		{
			base.Validate();
			if (Field.Required && (Value == null || Value.ToString().Length == 0))
			{
				base.ErrorMessage = SPResource.GetString("MissingRequiredField");
				base.IsValid = false;
			}
			else if (base.List != null && base.List.BaseType == SPBaseType.DocumentLibrary && Value != null && (long)Value.ToString().Length > 255L)
			{
				base.ErrorMessage = SPResource.GetString("InputLengthGreaterThanMaxLength", 255L);
				base.IsValid = false;
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.BaseChoiceField" /> class. </summary>
	protected BaseChoiceField()
	{
	}
}
