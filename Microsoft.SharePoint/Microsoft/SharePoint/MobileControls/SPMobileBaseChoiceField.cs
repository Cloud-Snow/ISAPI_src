using System;
using System.Collections;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Provides core functionality for controls that render fields whose value is usually selected by users from a set of options, such as a drop-down list, a set of option buttons, or a set of check boxes.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileBaseChoiceField : SPMobileBaseFieldControl
{
	private RequiredFieldValidator m_RequiredFieldValidatorControl;

	private SPMobileSafeSelectionList m_selectionListControl;

	/// <summary>When overridden in a derived class, gets a key for looking up, in the mobile web.config file, the maximum number of choices users can be given by the choice field. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents a key that is assigned to a particular number in the mobile web.config file. </returns>
	protected virtual string OptionNumberLimitKey => string.Empty;

	protected virtual string ValidationControlId => m_selectionListControl.ID;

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

	/// <summary>Gets the maximum number of choices the field can offer to users.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the maximum number of options, set in the mobile web.config file, that the field presents to users. </returns>
	public int OptionNumberLimit
	{
		get
		{
			string optionNumberLimitKey = OptionNumberLimitKey;
			return SPMobileUtility.GetMobileConfigValueAsInt(Web, optionNumberLimitKey);
		}
	}

	/// <summary>When overridden in a derived class, gets a key for looking up, in the mobile web.config file, the maximum length, in characters, that any option can have. </summary>
	/// <returns>A <see cref="T:System.String" /> that holds a key that is assigned to a particular number in the mobile web.config file. </returns>
	protected virtual string OptionTextLengthLimitKey => string.Empty;

	/// <summary>Gets the maximum number of characters that any given option in the choice field can have. </summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the maximum, set in the mobile web.config file, number of characters that any given choice can have.</returns>
	public int OptionTextLengthLimit
	{
		get
		{
			string optionTextLengthLimitKey = OptionTextLengthLimitKey;
			return SPMobileUtility.GetMobileConfigValueAsInt(Web, optionTextLengthLimitKey);
		}
	}

	/// <summary>When overridden in a derived class, gets a key for looking up, in the mobile web.config file, the maximum number of selected choices in a choice field that are shown in a list view or on an item Display page.</summary>
	/// <returns>A <see cref="T:System.String" /> that holds a key that is assigned to a particular number in the mobile web.config file. </returns>
	protected virtual string DisplaySelectionNumberLimitKey => string.Empty;

	/// <summary>Gets the maximum number of selected choices in a choice field that is shown in a list view or on an item Display page. </summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the maximum number of selected choices, set in the mobile web.config file, that the field presents to users on an item display page. </returns>
	public int DisplaySelectionNumberLimit
	{
		get
		{
			string displaySelectionNumberLimitKey = DisplaySelectionNumberLimitKey;
			return SPMobileUtility.GetMobileConfigValueAsInt(Web, displaySelectionNumberLimitKey);
		}
	}

	/// <summary>Gets the currently selected value in the UI. </summary>
	/// <returns>A <see cref="T:System.Object" /> that represents the value that is currently selected in the UI. </returns>
	public override object Value
	{
		get
		{
			object result = null;
			if (SelectionListControl.Selection != null)
			{
				result = SelectionListControl.Selection.Value;
			}
			return result;
		}
	}

	internal virtual SPMobileSafeSelectionList SelectionListControl
	{
		get
		{
			if (m_selectionListControl == null)
			{
				m_selectionListControl = new SPMobileSafeSelectionList();
				m_selectionListControl.BreakAfter = false;
				if (IsForm && PageType != PAGETYPE.PAGE_DISPLAYFORM)
				{
					m_selectionListControl.ID = Field.InternalName + "_SelectionList";
				}
			}
			return m_selectionListControl;
		}
	}

	internal override bool IsViewFilterField => true;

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

	/// <summary>Creates a control for rendering the field on an edit page. </summary>
	/// <returns>A <see cref="T:System.Web.UI.MobileControls.MobileControl" /> that renders the field on an edit page. </returns>
	protected override MobileControl CreateControlForEdit()
	{
		MobileControl result = null;
		if (Item != null)
		{
			result = CreateControlForNew();
		}
		return result;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseChoiceField" /> class. </summary>
	public SPMobileBaseChoiceField()
	{
	}
}
