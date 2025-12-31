using System;
using System.Security.Permissions;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy.OM.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class MetadataColSettings : LayoutsPageBase
{
	protected Button okButton;

	protected InputFormCheckBox CheckBoxEnterpriseKeywords;

	protected CheckBox CheckBoxPromoteMetadata;

	protected InputFormSection KeywordsSection;

	protected InputFormSection MDPushSection;

	private MetadataListFieldSettings listFieldSettings;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.ManageLists;

	private SPList ContextList
	{
		get
		{
			SPList sPList = null;
			if (sPList == null)
			{
				Guid value = SPRequestParameterUtility.GetValue<Guid>(base.Request, "List");
				sPList = SPContext.Current.Web.Lists[value];
			}
			if (sPList == null)
			{
				throw new ArgumentNullException("context list");
			}
			return sPList;
		}
	}

	protected MetadataColSettings()
	{
		base.RightsCheckMode = RightsCheckModes.OnPreInit;
	}

	protected override void OnLoad(EventArgs e)
	{
		listFieldSettings = new MetadataListFieldSettings(ContextList);
		if (ContextList.BaseType != SPBaseType.DocumentLibrary || (SPContext.Current != null && VariantConfiguration.IsExpFeatureToggleEnabled(SPContext.Current, ExpFeatureId.DeprecateTagsAndNotesExport)))
		{
			MDPushSection.Visible = false;
		}
		if (!base.IsPostBack)
		{
			CheckBoxEnterpriseKeywords.Checked = listFieldSettings.EnableKeywordsField;
			CheckBoxPromoteMetadata.Checked = listFieldSettings.EnableMetadataPromotion;
			if (CheckBoxEnterpriseKeywords.Checked)
			{
				CheckBoxEnterpriseKeywords.Enabled = false;
			}
			else if (listFieldSettings.ListHasKeywordsField && !listFieldSettings.KeywordsFieldExistsInContentTypes(bAdd: false))
			{
				CheckBoxEnterpriseKeywords.LabelText = (string)GetGlobalResourceObject("taxonomy", "metadatacolsettings_kewords_cbdesc2");
				KeywordsSection.Description = (string)GetGlobalResourceObject("taxonomy", "metadatacolsettings_kewords_desc2");
			}
		}
	}

	protected void OkButton_Click(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest())
		{
			throw new SPException(Resources.GetString("TSMTDataCorruption"));
		}
		listFieldSettings.EnableKeywordsField = CheckBoxEnterpriseKeywords.Checked;
		listFieldSettings.EnableMetadataPromotion = CheckBoxPromoteMetadata.Checked;
		listFieldSettings.Update();
		SPUtility.Redirect("listedit.aspx", SPRedirectFlags.RelativeToLayoutsPage, Context, "List=" + SPHttpUtility.UrlKeyValueEncode(ContextList.ID.ToString()));
	}
}
