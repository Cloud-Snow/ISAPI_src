using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a field that gets a value when a user picks exactly one option from a finite number of options.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileChoiceField : SPMobileBaseChoiceField
{
	private int m_selectedFillInTextIndex = -1;

	/// <summary>Gets a key for looking up, in the mobile web.config file, the maximum number of choices users can be given by the choice field. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents a key that is assigned to a particular number in the mobile web.config file. </returns>
	protected override string OptionNumberLimitKey => "mobile_choicefieldoptionnumberlimit";

	/// <summary>Gets a key for looking up, in the mobile web.config file, the maximum length, in characters, that any option can have. </summary>
	/// <returns>A <see cref="T:System.String" /> that holds a key that is assigned to a particular number in the mobile web.config file. </returns>
	protected override string OptionTextLengthLimitKey => "mobile_choicefieldoptiontextlimit";

	/// <summary>Gets a key for looking up, in the mobile web.config file, the maximum number of selected choices in a choice field that are shown in a list view or on an item Display page. Use this property only in the derived class <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileMultiChoiceField" />.</summary>
	/// <returns>A <see cref="T:System.String" /> that holds a key that is assigned to a particular number in the mobile web.config file. </returns>
	protected override string DisplaySelectionNumberLimitKey => "mobile_multichoice_displaylimitforselectedchoices";

	/// <summary>Gets the field that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileChoiceField" /> control is rendering. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldChoice" /> that represents the field that is being rendered. </returns>
	public virtual SPFieldChoice ChoiceField => Field as SPFieldChoice;

	protected virtual StringCollection ChoiceOptionTexts
	{
		get
		{
			if (ChoiceField == null)
			{
				throw new SPException(SPResource.GetString("FieldNotFound", base.FieldName));
			}
			return ChoiceField.Choices;
		}
	}

	/// <summary>Gets the number of options the field contains. </summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the total number of options that are contained by the field. </returns>
	public virtual int OptionCount => ChoiceOptionTexts.Count;

	/// <summary>Gets a value that indicates whether the field is read only. </summary>
	/// <returns>true if the field is read only; otherwise, false. The default is false.</returns>
	public override bool ReadOnly
	{
		get
		{
			if (PageType == PAGETYPE.PAGE_EDITFORM)
			{
				if (base.OptionNumberLimit > 0)
				{
					return OptionCount > base.OptionNumberLimit;
				}
				return false;
			}
			return false;
		}
	}

	/// <summary>Gets a value indicating whether the rendering of the field is truncated when the size of the field exceeds the rendering limit of the mobile site.</summary>
	/// <returns>true, if the rendering of the field is truncated when the size of the field exceeds the rendering limit; otherwise, false.</returns>
	protected override bool NeedEllipsisRendering
	{
		get
		{
			if (EllipsisEnabled)
			{
				return IsEllipsisRenderingPageType;
			}
			return false;
		}
	}

	internal bool FillInChoice
	{
		get
		{
			if (!(Field is SPFieldMultiChoice sPFieldMultiChoice))
			{
				return false;
			}
			return sPFieldMultiChoice.FillInChoice;
		}
	}

	internal List<string> SelectedElements
	{
		get
		{
			string fieldValue = Convert.ToString(ItemFieldValue, CultureInfo.InvariantCulture);
			SPFieldMultiChoiceValue sPFieldMultiChoiceValue = new SPFieldMultiChoiceValue(fieldValue);
			List<string> list = new List<string>(sPFieldMultiChoiceValue.Count);
			for (int i = 0; i < sPFieldMultiChoiceValue.Count; i++)
			{
				list.Add(sPFieldMultiChoiceValue[i]);
			}
			return list;
		}
	}

	internal int SelectedFillInTextIndex
	{
		get
		{
			if (FillInChoice && m_selectedFillInTextIndex == -1)
			{
				StringCollection choiceOptionTexts = ChoiceOptionTexts;
				if (choiceOptionTexts == null)
				{
					return -1;
				}
				for (int i = 0; i < SelectedElements.Count; i++)
				{
					if (!choiceOptionTexts.Contains(SelectedElements[i]))
					{
						m_selectedFillInTextIndex = i;
						break;
					}
				}
			}
			return m_selectedFillInTextIndex;
		}
	}

	/// <summary>Gets a message warning that not all the options are visible. </summary>
	/// <returns>A <see cref="T:System.String" /> that not all the possible options for the choice field are visible. </returns>
	[Obsolete("Do not use this property since it is deprecated.")]
	protected virtual string WarningMessage
	{
		get
		{
			if (base.OptionNumberLimit > 0 && OptionCount > base.OptionNumberLimit)
			{
				CultureInfo invariantCulture = CultureInfo.InvariantCulture;
				string format = SPResource.GetString("WarningMessageChoiceLimit");
				string text = Convert.ToString(base.OptionNumberLimit, invariantCulture);
				return string.Format(invariantCulture, format, new object[1] { text });
			}
			return string.Empty;
		}
	}

	/// <summary>Creates a child selection control that renders the field on a New (item) page, subject to rendering limits.</summary>
	/// <returns>A <see cref="T:System.UI.Web.MobileControls.MobileControl" /> selection control that renders the field. </returns>
	protected override MobileControl CreateControlForNew()
	{
		if (ReadOnly)
		{
			return CreateControlForDisplay();
		}
		return CreateChoiceControl();
	}

	/// <summary>Creates a child <see cref="T:System.UI.Web.MobileControls.Label" /> control that renders the current value of the field on a Display page, subject to rendering limits.</summary>
	/// <returns>A <see cref="T:System.UI.Web.MobileControls.MobileControl" /> (specifically, a <see cref="T:System.UI.Web.MobileControls.Label" />) that renders the current value of the field. </returns>
	protected override MobileControl CreateControlForDisplay()
	{
		if (Item != null && Field != null)
		{
			int textLimit = base.OptionTextLengthLimit;
			int limit = base.DisplaySelectionNumberLimit;
			if (!NeedEllipsisRendering)
			{
				textLimit = (limit = 0);
			}
			string fieldValueAsText = Field.GetFieldValueAsText(ItemFieldValue);
			string str = SPMobileChoiceParser.Parse(fieldValueAsText, textLimit);
			LabelControl.Text = SPMobileChoiceParser.ToDisplayText(str, limit);
		}
		return LabelControl;
	}

	/// <summary>Creates a child <see cref="T:System.UI.Web.MobileControls.Label" /> control that renders the current value of the field (column) in a row on a list view page, subject to rendering limits.</summary>
	/// <returns>A <see cref="T:System.UI.Web.MobileControls.MobileControl" /> (specifically, a <see cref="T:System.UI.Web.MobileControls.Label" />) that renders the current value of the field. </returns>
	protected override MobileControl CreateControlForView()
	{
		if (Item != null && Field != null)
		{
			string str = Convert.ToString(ItemFieldValue, CultureInfo.InvariantCulture);
			string str2 = SPMobileChoiceParser.Parse(str, 0);
			int limit = 0;
			if (NeedEllipsisRendering)
			{
				limit = TextLengthLimit;
			}
			LabelControl.Text = SPMobileChoiceParser.ToViewText(str2, limit);
		}
		return LabelControl;
	}

	/// <summary>Creates a control that renders a selection list including all options up to the rendering limit (<see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseChoiceField.OptionNumberLimit" />). </summary>
	/// <returns>A <see cref="T:System.UI.Web.MobileControls.MobileControl" /> from which one option from a finite list can be selected. </returns>
	protected virtual MobileControl CreateChoiceControl()
	{
		StringCollection choiceOptionTexts = ChoiceOptionTexts;
		if (choiceOptionTexts == null)
		{
			return null;
		}
		SelectionListControl.Items.Clear();
		string fieldValueAsText = Field.GetFieldValueAsText(ItemFieldValue);
		if (string.IsNullOrEmpty(fieldValueAsText))
		{
			SelectionListControl.Items.Add(new MobileListItem(string.Empty, string.Empty));
		}
		for (int i = 0; i < choiceOptionTexts.Count && (base.OptionNumberLimit <= 0 || i < base.OptionNumberLimit); i++)
		{
			string text = choiceOptionTexts[i];
			string ellipsisString = SPMobileUtility.GetEllipsisString(text, base.OptionTextLengthLimit);
			MobileListItem mobileListItem = new MobileListItem(ellipsisString, text);
			if (text.Equals(fieldValueAsText))
			{
				mobileListItem.Selected = true;
			}
			SelectionListControl.Items.Add(mobileListItem);
		}
		SetFillInTextToChoiceField();
		return SelectionListControl;
	}

	protected void SetFillInTextToChoiceField()
	{
		if (PageType == PAGETYPE.PAGE_EDITFORM && SelectedFillInTextIndex >= 0)
		{
			SPMobileUtility.InsertAsFirstListItem(SelectionListControl, SelectedElements[SelectedFillInTextIndex], SelectedElements[SelectedFillInTextIndex], base.OptionTextLengthLimit);
			int count = SelectionListControl.Items.Count;
			if (base.OptionNumberLimit > 0 && base.OptionNumberLimit < count)
			{
				SelectionListControl.Items.RemoveAt(count - 1);
			}
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileChoiceField" /> class. </summary>
	public SPMobileChoiceField()
	{
	}
}
