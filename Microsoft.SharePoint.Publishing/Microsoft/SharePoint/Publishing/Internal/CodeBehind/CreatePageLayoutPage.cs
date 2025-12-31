using System;
using System.Collections;
using System.Collections.ObjectModel;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class CreatePageLayoutPage : BasePublishingPage
{
	protected GroupedDropDownList selector;

	protected HyperLink linkCreateContentType;

	protected GroupedItemPicker layoutVarLabelsPicker;

	protected TextBox nameTextBox;

	protected TextBox titleTextBox;

	protected TextBox descriptionTextBox;

	public static readonly SPBasePermissions RequiredRightsMask = SPBasePermissions.ViewListItems | SPBasePermissions.AddListItems | SPBasePermissions.EditListItems | SPBasePermissions.OpenItems | SPBasePermissions.ViewPages;

	private PageLayoutCollection pageLayoutCollection;

	private SPFolder folder;

	protected override SPBasePermissions RightsRequired => RequiredRightsMask;

	private string PageLayoutName => nameTextBox.Text.Trim();

	private string FolderString => base.Request.QueryString["RootFolder"];

	public SPFolder CurrentFolder
	{
		get
		{
			if (folder == null)
			{
				if (string.IsNullOrEmpty(FolderString))
				{
					folder = PageLayoutCollection.LayoutsDocumentLibrary.RootFolder;
				}
				else
				{
					folder = base.Web.Site.RootWeb.GetFolder(FolderString);
				}
			}
			return folder;
		}
	}

	public PageLayoutCollection PageLayoutCollection
	{
		get
		{
			if (pageLayoutCollection == null)
			{
				pageLayoutCollection = new PublishingSite(base.Web.Site).PageLayouts;
			}
			return pageLayoutCollection;
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (!Page.IsPostBack)
		{
			ToggleNewContentTypeLinkVisibility();
			LoadContentTypes();
			LoadLabels();
		}
	}

	private void ToggleNewContentTypeLinkVisibility()
	{
		linkCreateContentType.Visible = !base.Site.IsSmallBusinessWebsite();
	}

	protected void ButtonRefresh_Click(object sender, EventArgs e)
	{
		LoadContentTypes();
	}

	protected void ButtonCreatePageLayout_Click(object sender, EventArgs e)
	{
		ULS.SendTraceTag(913273955u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePageLayout: Start creating new layout master page...");
		if (!Page.IsValid)
		{
			ULS.SendTraceTag(913273956u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "CreatePageLayout: Page.IsValid is false");
			return;
		}
		string pageLayoutName = PageLayoutName;
		string value = selector.Value;
		SPContentTypeId associatedContentTypeId = new SPContentTypeId(value);
		StringBuilder stringBuilder = new StringBuilder(255);
		foreach (string selectedId in layoutVarLabelsPicker.SelectedIds)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(", ");
			}
			stringBuilder.Append(selectedId);
		}
		string associatedVariations = stringBuilder.ToString();
		try
		{
			PageLayout pageLayout = PageLayoutCollection.Add(pageLayoutName, associatedContentTypeId, null, associatedVariations, CurrentFolder);
			string text = titleTextBox.Text.Trim();
			string text2 = descriptionTextBox.Text.Trim();
			bool flag = false;
			if (text.Length > 0)
			{
				pageLayout.Title = text;
				flag = true;
			}
			if (text2.Length > 0)
			{
				pageLayout.Description = text2;
				flag = true;
			}
			if (flag)
			{
				pageLayout.Update();
			}
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(946304886u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePageLayout: exception during creation. Exception = {0}.", ex.ToString());
			throw;
		}
		if (FinishUrl == null)
		{
			FinishUrl = CurrentFolder.ServerRelativeUrl;
		}
		ULS.SendTraceTag(913273958u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "CreatePageLayout: End creating new layout master page...");
		SPUtility.Redirect(FinishUrl, SPRedirectFlags.UseSource, Context);
	}

	private void LoadContentTypes()
	{
		SPWeb rootWeb = base.Web.Site.RootWeb;
		SPContentTypeCollection availableContentTypes = rootWeb.AvailableContentTypes;
		selector.Clear();
		int num = 0;
		foreach (SPContentType item in availableContentTypes)
		{
			if ((!base.Site.IsSmallBusinessWebsite() && item.Id.IsChildOf(ContentTypeId.Page)) || (base.Site.IsSmallBusinessWebsite() && (item.Id.Equals(ContentTypeId.Page) || item.Id.IsChildOf(SmallBusinessWebsiteContentTypeId.Page))))
			{
				selector.AddChoice(item.Id.ToString(), item.Name, item.Description, item.Group);
				num = checked(num + 1);
			}
		}
		if (num == 0)
		{
			throw new SPException(Resources.GetString("ErrorNoContentTypeToSelect"));
		}
	}

	private void LoadLabels()
	{
		Guid siteID = base.Site.ID;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			using SPSite site = new SPSite(siteID);
			using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(site);
			ReadOnlyCollection<VariationLabel> labels = variationSettings.Labels;
			if (labels != null)
			{
				SortedList sortedList = new SortedList(new Comparer(new CultureInfo(Convert.ToInt32(CommonUtilities.GetCurrentUserOrWebCollationLCID(SPContext.Current.Web)))));
				foreach (VariationLabel item in labels)
				{
					sortedList.Add(item.Title, item);
				}
				{
					foreach (VariationLabel value in sortedList.Values)
					{
						layoutVarLabelsPicker.AddChoice(value.Title, value.Title, value.Title, Resources.GetString("GroupItemPickerGroupAll"));
					}
					return;
				}
			}
		});
	}
}
