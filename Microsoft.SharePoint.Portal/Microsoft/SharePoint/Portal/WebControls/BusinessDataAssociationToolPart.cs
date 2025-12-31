using System;
using System.Globalization;
using System.Web.UI.WebControls;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class BusinessDataAssociationToolPart : BusinessDataListToolPart
{
	protected DropDownList associationDropDown;

	protected override string CurrentViewName
	{
		get
		{
			string result = string.Empty;
			if (associationDropDown.SelectedIndex > 0)
			{
				result = associationDropDown.SelectedValue;
			}
			return result;
		}
	}

	protected override Microsoft.SharePoint.WebControls.BdcDataSourceMode DataSourceMode => Microsoft.SharePoint.WebControls.BdcDataSourceMode.AssociationList;

	public BusinessDataAssociationToolPart()
	{
		Title = StringResourceManager.GetString(LocStringId.BusinessDataAssociationListToolPart_Title_Text);
	}

	public override void ApplyChanges()
	{
		BusinessDataAssociationWebPart businessDataAssociationWebPart = (BusinessDataAssociationWebPart)associatedWebPart;
		string text = businessDataAssociationWebPart.AssociationName;
		if (associationDropDown.Items.Count > 0 && text == associationDropDown.Items[0].Value)
		{
			text = string.Empty;
		}
		businessDataAssociationWebPart.AssociationName = CurrentViewName;
		shouldRegenerateView = !BdcUtility.AreStringsEquivalent(text, businessDataAssociationWebPart.AssociationName);
		base.ApplyChanges();
		if (!BdcUtility.AreStringsEquivalent(text, CurrentViewName))
		{
			RemoveConnections();
		}
	}

	protected override void ApplyOtherChanges()
	{
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		associatedWebPart = (BusinessDataAssociationWebPart)base.ParentToolPane.SelectedWebPart;
	}

	protected override void AddOtherChildControls()
	{
		associationDropDown = new DropDownList();
		associationDropDown.ID = "BdtpAssociationDropDown";
		AddToolPaneControl(WCUtil.Text(LocStringId.BusinessDataAssociationListToolPart_Association_Label), null, true, associationDropDown);
	}

	protected override void AddEntityPickerValidators(Microsoft.SharePoint.WebControls.EntityPicker entityPicker)
	{
		entityPicker.AddBdcAccessorMatchValidator(BdcUtility.BdcAccessorMatchValidators.ValidateEntitySecurity);
		base.entityPicker.AddBdcAccessorMatchValidator(BdcUtility.BdcAccessorMatchValidators.ValidateDestinationAssociationExistence);
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		PopulateOtherControls();
	}

	protected override void PopulateOtherControls()
	{
		PopulateAssociationBox();
	}

	protected override void SetDataSourceMarkupProperties(Microsoft.SharePoint.WebControls.BdcDataSource bdcDataSource)
	{
		base.SetDataSourceMarkupProperties(bdcDataSource);
		bdcDataSource.AssociationName = ((BusinessDataAssociationWebPart)associatedWebPart).AssociationName;
	}

	private void PopulateAssociationBox()
	{
		associationDropDown.Items.Clear();
		IEntity entity = GetEntity();
		if (entity == null)
		{
			return;
		}
		BusinessDataAssociationWebPart businessDataAssociationWebPart = (BusinessDataAssociationWebPart)associatedWebPart;
		string text = string.Empty;
		if (BdcUtility.GetDefaultMethod(entity, MethodInstanceType.AssociationNavigator) is IAssociation association)
		{
			text = association.Name;
			string localizedName = BdcUtility.GetLocalizedName(association);
			associationDropDown.Items.Add(new ListItem(string.Format(CultureInfo.CurrentUICulture, StringResourceManager.GetString(LocStringId.BusinessDataAssociationListToolPart_DefaultView_Text), new object[1] { localizedName }), text));
		}
		INamedAssociationDictionary destinationAssociations = entity.GetDestinationAssociations();
		foreach (IAssociation value in destinationAssociations.Values)
		{
			if (!string.Equals(value.Name, text, StringComparison.Ordinal))
			{
				string localizedName2 = BdcUtility.GetLocalizedName(value);
				associationDropDown.Items.Add(new ListItem(localizedName2, value.Name));
				if (string.Equals(businessDataAssociationWebPart.AssociationName, value.Name, StringComparison.Ordinal))
				{
					associationDropDown.SelectedIndex = checked(associationDropDown.Items.Count - 1);
				}
			}
		}
	}
}
