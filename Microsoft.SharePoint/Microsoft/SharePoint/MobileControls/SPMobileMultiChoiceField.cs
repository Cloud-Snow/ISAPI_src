using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a field, on a mobile page, in which users can select multiple values. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileMultiChoiceField : SPMobileChoiceField
{
	/// <summary>Gets the field that the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileMultiChoiceField" /> control is rendering. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldMultiChoice" /> object that represents the field that is being rendered. </returns>
	public SPFieldMultiChoice MultiChoiceField => Field as SPFieldMultiChoice;

	protected override StringCollection ChoiceOptionTexts
	{
		get
		{
			if (MultiChoiceField == null)
			{
				throw new SPException(SPResource.GetString("FieldNotFound", base.FieldName));
			}
			return MultiChoiceField.Choices;
		}
	}

	/// <summary>Gets the number of options the field contains. </summary>
	/// <returns>A <see cref="T:System.Int32" /> object that represents the total number of options contained by the field. </returns>
	public override int OptionCount
	{
		get
		{
			SPFieldMultiChoice multiChoiceField = MultiChoiceField;
			if (multiChoiceField != null && multiChoiceField.Choices != null)
			{
				return multiChoiceField.Choices.Count;
			}
			return base.OptionCount;
		}
	}

	public override bool ReadOnly
	{
		get
		{
			if (PageType == PAGETYPE.PAGE_EDITFORM && base.SelectedFillInTextIndex > 0)
			{
				if (base.OptionNumberLimit > 0)
				{
					return OptionCount >= base.OptionNumberLimit;
				}
				return false;
			}
			return base.ReadOnly;
		}
	}

	/// <summary>Gets a delimited string that holds all the currently selected options in the UI.</summary>
	/// <returns>A <see cref="T:System.Object" />; specifically, a <see cref="T:System.String" /> representing options that are delimited with ";#".</returns>
	public override object Value
	{
		get
		{
			List<string> list = new List<string>();
			foreach (MobileListItem item in SelectionListControl.Items)
			{
				if (item.Selected)
				{
					list.Add(item.Value);
				}
			}
			if (list != null && list.Count > 0)
			{
				string text = ";#";
				{
					foreach (string item2 in list)
					{
						text = text + item2 + ";#";
					}
					return text;
				}
			}
			return null;
		}
	}

	protected override MobileControl CreateChoiceControl()
	{
		StringCollection choiceOptionTexts = ChoiceOptionTexts;
		if (choiceOptionTexts == null)
		{
			return null;
		}
		SelectionListControl.Items.Clear();
		SelectionListControl.SelectType = ListSelectType.MultiSelectListBox;
		for (int i = 0; i < choiceOptionTexts.Count && (base.OptionNumberLimit <= 0 || i < base.OptionNumberLimit); i++)
		{
			string text = choiceOptionTexts[i];
			string ellipsisString = SPMobileUtility.GetEllipsisString(text, base.OptionTextLengthLimit);
			MobileListItem mobileListItem = new MobileListItem(ellipsisString, text);
			if (!Page.IsPostBack && base.SelectedElements.Contains(text))
			{
				mobileListItem.Selected = true;
			}
			SelectionListControl.Items.Add(mobileListItem);
		}
		SetFillInTextToChoiceField();
		return SelectionListControl;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileMultiChoiceField" /> class. </summary>
	public SPMobileMultiChoiceField()
	{
	}
}
