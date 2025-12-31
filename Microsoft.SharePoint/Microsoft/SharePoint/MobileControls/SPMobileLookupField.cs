using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders, on a mobile page, a lookup field in a manner that is appropriate to the type of page, such as New, Edit, or Display. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileLookupField : SPMobileChoiceField
{
	private SPListItemCollection m_lookupListItems;

	private SPList m_LookupList;

	private SPField m_LookupField;

	private int m_LookupId;

	private string m_LookupValue;

	private object m_LookupFieldValue;

	/// <summary>Gets a key for looking up, in the mobile web.config file, the maximum number of choices users can be given by the lookup field. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents a key that is assigned to a particular number in the mobile web.config file. </returns>
	protected override string OptionNumberLimitKey => "mobile_lookupfieldoptionnumberlimit";

	/// <summary>Gets a key for looking up, in the mobile web.config file, the maximum length, in characters, that any option can have. </summary>
	/// <returns>A <see cref="T:System.String" /> that holds a key that is assigned to a particular number in the mobile web.config file. </returns>
	protected override string OptionTextLengthLimitKey => "mobile_lookupfieldoptiontextlimit";

	/// <summary>Gets a key for looking up, in the mobile web.config file, the maximum number of selected choices in a lookup field that are shown in a list view or on an item Display page.</summary>
	/// <returns>A <see cref="T:System.String" /> that holds a key that is assigned to a particular number in the mobile web.config file. </returns>
	protected override string DisplaySelectionNumberLimitKey => "mobile_multilookup_displaylimitforselectedlookups";

	/// <summary>Gets the number of options the field contains. </summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the total number of options that are contained by the field. </returns>
	public override int OptionCount
	{
		get
		{
			if (LookupListItems != null)
			{
				return LookupListItems.Count;
			}
			return 0;
		}
	}

	internal MobileListItem NoneOption
	{
		get
		{
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			string value = Convert.ToString(0, invariantCulture);
			string source = SPResource.GetString("LookupFieldNoneOption");
			source = SPMobileUtility.GetEllipsisString(source, base.OptionTextLengthLimit);
			return new MobileListItem(source, value);
		}
	}

	internal SPListItemCollection LookupListItems
	{
		get
		{
			if (m_lookupListItems == null && LookupField != null)
			{
				StringBuilder stringBuilder = new StringBuilder();
				stringBuilder.Append("<FieldRef Name='Title'/>");
				stringBuilder.Append("<FieldRef Name='ID'/>");
				stringBuilder.Append("<FieldRef Name='" + LookupField.InternalName + "'/>");
				SPQuery sPQuery = new SPQuery();
				sPQuery.RowLimit = (uint)SPMobileUtility.GetRowLimit(Web);
				sPQuery.ViewFields = stringBuilder.ToString();
				sPQuery.Query = "<OrderBy><FieldRef Name='" + LookupField.InternalName + "'/></OrderBy>";
				m_lookupListItems = LookupList.GetItems(sPQuery);
			}
			return m_lookupListItems;
		}
	}

	/// <summary>Gets the list from which the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileLookupField" /> looks up a value.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPList" /> that represents the list from which <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileLookupField" /> looks up values. </returns>
	protected virtual SPList LookupList
	{
		get
		{
			if (m_LookupList == null && Field is SPFieldLookup field)
			{
				m_LookupList = SPMobileUtility.GetLookupList(field, Web);
			}
			return m_LookupList;
		}
	}

	/// <summary>Gets the field (column) in the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileLookupField.LookupList" /> property in which the lookup occurs. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPField" /> object that represents the field that is the lookup source. </returns>
	protected virtual SPField LookupField
	{
		get
		{
			if (m_LookupField == null && Field is SPFieldLookup field)
			{
				m_LookupField = SPMobileUtility.GetLookupField(field, Web);
			}
			return m_LookupField;
		}
	}

	/// <summary>Gets the ID of the lookup field.</summary>
	/// <returns>A <see cref="T:System.Int32" /> that represents the ID of the lookup field. </returns>
	protected virtual int LookupId
	{
		get
		{
			if (m_LookupId == 0 && LookupFieldValue != null && LookupFieldValue is SPFieldLookupValue sPFieldLookupValue)
			{
				m_LookupId = sPFieldLookupValue.LookupId;
			}
			return m_LookupId;
		}
	}

	/// <summary>Gets a list of IDs of lookup fields.</summary>
	/// <returns>An <see cref="T:System.Collections.Generic.IList" />&lt;<see cref="T:System.Int32" />&gt; that represents a set of field ID numbers. </returns>
	protected virtual IList<int> LookupIds => null;

	/// <summary>Gets the value to look up as a string. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the value that is looked up.</returns>
	protected virtual string LookupValue
	{
		get
		{
			if (string.IsNullOrEmpty(m_LookupValue) && LookupFieldValue != null && LookupFieldValue is SPFieldLookupValue sPFieldLookupValue)
			{
				m_LookupValue = sPFieldLookupValue.LookupValue;
			}
			return m_LookupValue;
		}
	}

	/// <summary>Gets the lookup value as a special class that holds both a field ID and the lookup value as a <see cref="T:System.String" />.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFieldLookupValue" /> that represents the lookup value and the ID of the lookup field. </returns>
	protected virtual object LookupFieldValue
	{
		get
		{
			if (m_LookupFieldValue == null)
			{
				string value = Convert.ToString(ItemFieldValue, CultureInfo.InvariantCulture);
				m_LookupFieldValue = Field.GetFieldValue(value);
			}
			return m_LookupFieldValue;
		}
	}

	internal override bool IsViewFilterField
	{
		get
		{
			if (LookupField != null)
			{
				SPMobileBaseFieldControl fieldRenderingMobileControl = LookupField.FieldRenderingMobileControl;
				fieldRenderingMobileControl.Field = LookupField;
				return fieldRenderingMobileControl.IsViewFilterField;
			}
			return false;
		}
	}

	protected override MobileControl CreateControlForDisplay()
	{
		if (LookupField != null && (LookupField is SPFieldDateTime || LookupField is SPFieldNumber))
		{
			return CreateControlForView();
		}
		return base.CreateControlForDisplay();
	}

	/// <summary>Creates a child <see cref="T:System.UI.Web.MobileControls.Label" /> control that renders the current value of the field (column) in a row on a list view page, subject to rendering limits.</summary>
	/// <returns>A <see cref="T:System.UI.Web.MobileControls.MobileControl" /> (specifically, a <see cref="T:System.UI.Web.MobileControls.Label" />) that renders the current value of the field. </returns>
	protected override MobileControl CreateControlForView()
	{
		if (Field is SPFieldLookup sPFieldLookup && ItemFieldValue != null)
		{
			int length = 0;
			if (NeedEllipsisRendering)
			{
				length = TextLengthLimit;
			}
			string fieldValueAsText = sPFieldLookup.GetFieldValueAsText(ItemFieldValue);
			LabelControl.Text = SPMobileUtility.GetEllipsisString(fieldValueAsText, length);
			return LabelControl;
		}
		return base.CreateControlForView();
	}

	/// <summary>Creates a control that renders a selection list and includes all options up to the rendering limit (<see cref="P:Microsoft.SharePoint.MobileControls.SPMobileBaseChoiceField.OptionNumberLimit" />). </summary>
	/// <returns>A <see cref="T:System.UI.Web.MobileControls.MobileControl" /> from which one option from a finite list can be selected. </returns>
	protected override MobileControl CreateChoiceControl()
	{
		if (LookupListItems == null)
		{
			return null;
		}
		SelectionListControl.Items.Clear();
		int num = 0;
		foreach (SPListItem lookupListItem in LookupListItems)
		{
			if (base.OptionNumberLimit <= 0 || num++ < base.OptionNumberLimit)
			{
				object value = lookupListItem[LookupField.InternalName];
				string fieldValueAsText = LookupField.GetFieldValueAsText(value);
				string ellipsisString = SPMobileUtility.GetEllipsisString(fieldValueAsText, base.OptionTextLengthLimit);
				string value2 = Convert.ToString(lookupListItem.ID, CultureInfo.InvariantCulture);
				MobileListItem mobileListItem = new MobileListItem(ellipsisString, value2);
				if (!Page.IsPostBack)
				{
					mobileListItem.Selected = lookupListItem.ID.Equals(LookupId);
				}
				SelectionListControl.Items.Add(mobileListItem);
				continue;
			}
			break;
		}
		if (!base.Required)
		{
			MobileListItem noneOption = NoneOption;
			SelectionListControl.Items.Insert(0, noneOption);
		}
		return SelectionListControl;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileLookupField" /> class. </summary>
	public SPMobileLookupField()
	{
	}
}
