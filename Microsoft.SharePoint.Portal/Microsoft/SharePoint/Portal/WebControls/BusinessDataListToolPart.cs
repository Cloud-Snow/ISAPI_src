using System;
using System.Globalization;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class BusinessDataListToolPart : BusinessDataToolPart
{
	private DropDownList findersDropDown;

	private CheckBox shouldDisplayStreamDataCheckBox;

	protected override string TitleFormatString => StringResourceManager.GetString(LocStringId.BusinessDataListToolPart_TitleFormatString_Text);

	protected virtual string CurrentViewName
	{
		get
		{
			string result = string.Empty;
			if (findersDropDown.SelectedIndex > 0)
			{
				result = findersDropDown.SelectedValue;
			}
			return result;
		}
	}

	protected virtual Microsoft.SharePoint.WebControls.BdcDataSourceMode DataSourceMode => Microsoft.SharePoint.WebControls.BdcDataSourceMode.List;

	public BusinessDataListToolPart()
	{
		Title = StringResourceManager.GetString(LocStringId.BusinessDataListToolPart_Title_Text);
	}

	public override void ApplyChanges()
	{
		BusinessDataListWebPart businessDataListWebPart = (BusinessDataListWebPart)associatedWebPart;
		string finderName = businessDataListWebPart.FinderName;
		bool flag = false;
		base.ApplyChanges();
		ApplyOtherChanges();
		if (!shouldRegenerateView && (!BdcUtility.AreStringsEquivalent(finderName, businessDataListWebPart.FinderName) || businessDataListWebPart.View == null))
		{
			shouldRegenerateView = true;
		}
		flag = businessDataListWebPart.ShouldDisplayStreamData != shouldDisplayStreamDataCheckBox.Checked;
		businessDataListWebPart.ShouldDisplayStreamData = shouldDisplayStreamDataCheckBox.Checked;
		if (shouldRegenerateView)
		{
			businessDataListWebPart.View = businessDataListWebPart.GetDefaultView();
			IView bdcView = businessDataListWebPart.GetBdcView();
			string xsl = null;
			if (bdcView != null)
			{
				xsl = BusinessDataWebPartXsl.GetListXsl(null, null, businessDataListWebPart.View, bdcView);
			}
			businessDataListWebPart.Xsl = xsl;
		}
		else if (flag)
		{
			View view = businessDataListWebPart.View;
			View view2 = new View();
			string xsl2 = null;
			IView bdcView2 = businessDataListWebPart.GetBdcView();
			if (view == null)
			{
				view = businessDataListWebPart.GetDefaultView();
			}
			view.CopyTo(view2);
			view2.DisplayStreamableFields = businessDataListWebPart.ShouldDisplayStreamData;
			if (bdcView2 != null)
			{
				xsl2 = BusinessDataWebPartXsl.GetListXsl(businessDataListWebPart.Xsl, view, view2, bdcView2);
			}
			businessDataListWebPart.Xsl = xsl2;
		}
		AddDataSourceMarkup();
	}

	protected virtual void ApplyOtherChanges()
	{
		BusinessDataListWebPart businessDataListWebPart = (BusinessDataListWebPart)associatedWebPart;
		businessDataListWebPart.FinderName = CurrentViewName;
	}

	protected override void CreateChildControls()
	{
		associatedWebPart = (BusinessDataListWebPart)base.ParentToolPane.SelectedWebPart;
		base.CreateChildControls();
		AddOtherChildControls();
		AddDisplayStreamableFieldsOption();
		AddDisplayToolBarOption();
		AddDisplayAnimationOption();
	}

	protected override void AddEntityPickerValidators(Microsoft.SharePoint.WebControls.EntityPicker entityPicker)
	{
		base.AddEntityPickerValidators(entityPicker);
		entityPicker.AddBdcAccessorMatchValidator(BdcUtility.BdcAccessorMatchValidators.ValidateFinderExistence);
	}

	protected virtual void AddOtherChildControls()
	{
		findersDropDown = new DropDownList();
		findersDropDown.ID = "BdtpFinderDropDown";
		AddToolPaneControl(StringResourceManager.GetString(LocStringId.BusinessDataListToolPart_Finders_Label), null, true, findersDropDown);
	}

	protected void AddDisplayStreamableFieldsOption()
	{
		shouldDisplayStreamDataCheckBox = new CheckBox();
		shouldDisplayStreamDataCheckBox.Checked = ((BusinessDataWebPart)associatedWebPart).ShouldDisplayStreamData;
		shouldDisplayStreamDataCheckBox.Text = SPHttpUtility.NoEncode(StringResourceManager.GetString(LocStringId.BusinessDataListToolPart_Display_Streamable_Fields));
		AddToolPaneControl(null, null, true, shouldDisplayStreamDataCheckBox);
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		PopulateOtherControls();
		shouldDisplayStreamDataCheckBox.Visible = DoesEntityHaveStreamableFields();
	}

	protected virtual void PopulateOtherControls()
	{
		PopulateFinderDropDown();
	}

	protected override void SetDataSourceMarkupProperties(Microsoft.SharePoint.WebControls.BdcDataSource bdcDataSource)
	{
		base.SetDataSourceMarkupProperties(bdcDataSource);
		bdcDataSource.FinderName = ((BusinessDataListWebPart)associatedWebPart).FinderName;
		bdcDataSource.Mode = DataSourceMode;
	}

	private void PopulateFinderDropDown()
	{
		findersDropDown.Items.Clear();
		IEntity entity = GetEntity();
		if (entity == null)
		{
			return;
		}
		string name = BdcUtility.GetDefaultMethod(entity, MethodInstanceType.Finder).Name;
		string localizedName = BdcUtility.GetLocalizedName(entity.GetMethodInstance(name, MethodInstanceType.Finder));
		BusinessDataListWebPart businessDataListWebPart = (BusinessDataListWebPart)associatedWebPart;
		findersDropDown.Items.Add(new ListItem(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.BusinessDataListToolPart_DefaultView_Text), new object[1] { localizedName }), name));
		findersDropDown.SelectedIndex = 0;
		foreach (IMethodInstance value in entity.GetMethodInstances(MethodInstanceType.Finder).Values)
		{
			if (!string.Equals(value.Name, name, StringComparison.Ordinal))
			{
				string localizedName2 = BdcUtility.GetLocalizedName(value);
				findersDropDown.Items.Add(new ListItem(localizedName2, value.Name));
				if (string.Equals(businessDataListWebPart.FinderName, value.Name, StringComparison.Ordinal))
				{
					findersDropDown.SelectedIndex = checked(findersDropDown.Items.Count - 1);
				}
			}
		}
	}
}
