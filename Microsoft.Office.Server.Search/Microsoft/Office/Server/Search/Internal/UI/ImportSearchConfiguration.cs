using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Portability;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ImportSearchConfiguration : SearchObjectAdminPageBase
{
	protected PageLevelError pageLevelError;

	protected Literal pageTitle;

	protected Literal pageTitleInTitleArea;

	protected HtmlInputFile inputFile;

	protected Label importMessage;

	private SearchObjectLevel level;

	private string requestedLevel;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(Page.Request, "request");
		requestedLevel = Page.Request["level"];
		SearchObjectAdminPageBase.GetSearchObjectLevel(requestedLevel, out level);
	}

	protected override void OnLoad(EventArgs args)
	{
		base.OnLoad(args);
		if (base.IsPostBack)
		{
			SPUtility.ValidateFormDigest();
		}
		string text = Page.Request["Status"];
		if (text != null)
		{
			importMessage.Text = SPHttpUtility.HtmlEncode(text);
		}
		pageTitle.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_PageTitle_Text));
		pageTitleInTitleArea.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_PageTitle_Text));
	}

	protected void ButtonImport_Click(object sender, EventArgs e)
	{
		if (inputFile == null)
		{
			importMessage.Text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_IncorrectFile));
			return;
		}
		SPLongOperation.Begin(delegate(SPLongOperation longOperation)
		{
			EnsureSearchConfigFeatureActivated();
			string source = "$Resources:Microsoft.Office.Server.Search,SearchConfigList_Name";
			string localizedString = SPUtility.GetLocalizedString(source, null, SPContext.Current.Web.Language);
			SPList sPList = SPContext.Current.Web.Lists.TryGetList(localizedString) as SPDocumentLibrary;
			if (sPList == null)
			{
				throw new SPException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_ListDoesNotExist_Text));
			}
			HttpPostedFile httpPostedFile = inputFile.PostedFile;
			if (httpPostedFile == null && base.Request.Files.Count > 0)
			{
				httpPostedFile = base.Request.Files[0];
			}
			string leafName = GetLeafName(httpPostedFile.FileName);
			SPFileCollectionAddParameters parameters = new SPFileCollectionAddParameters
			{
				Overwrite = true
			};
			SPFile sPFile = sPList.RootFolder.Files.Add(leafName, httpPostedFile.InputStream, parameters);
			SPListItem item = sPFile.Item;
			item["Status"] = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ImportSearchConfiguration_EventReceiver_Default);
			item["Scope"] = level;
			item["ConfigNotes"] = string.Empty;
			item.Update();
			longOperation.End(sPList.RootFolder.ServerRelativeUrl, SPRedirectFlags.Static, HttpContext.Current, "");
		});
	}

	private static string GetLeafName(string s)
	{
		int num = s.LastIndexOf('\\');
		if (num >= 0)
		{
			return s.Substring(num + 1);
		}
		return s;
	}

	private static void EnsureSearchConfigFeatureActivated()
	{
		Guid searchConfigurationSettingsFieldsFeatureId = SearchConfigurationPortability.SearchConfigurationSettingsFieldsFeatureId;
		Guid searchConfigurationSettingsContentTypeFeatureId = SearchConfigurationPortability.SearchConfigurationSettingsContentTypeFeatureId;
		Guid searchConfigurationSettingsListTemplateFeatureId = SearchConfigurationPortability.SearchConfigurationSettingsListTemplateFeatureId;
		Guid searchConfigurationSettingsListFeatureId = SearchConfigurationPortability.SearchConfigurationSettingsListFeatureId;
		ULS.SendTraceTag(2364739u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Ensuring that SearchConfig List feature is activated..");
		SPFeatureDefinitionCollection installedFeatures = null;
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			SPFarm local = SPFarm.Local;
			if (local != null)
			{
				installedFeatures = local.FeatureDefinitions;
			}
			else
			{
				ULS.SendTraceTag(2364740u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Search config settings - SPFarm.Local returned null!");
			}
		});
		if (installedFeatures == null)
		{
			return;
		}
		if (installedFeatures[searchConfigurationSettingsFieldsFeatureId] != null && installedFeatures[searchConfigurationSettingsContentTypeFeatureId] != null && installedFeatures[searchConfigurationSettingsListTemplateFeatureId] != null && installedFeatures[searchConfigurationSettingsListFeatureId] != null)
		{
			ULS.SendTraceTag(2364741u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search config settings features are installed. Verifying activation.");
			SPFeatureCollection features = SPContext.Current.Web.Features;
			if (features[searchConfigurationSettingsListFeatureId] != null)
			{
				ULS.SendTraceTag(2483975u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search config list already exists in the web.");
				return;
			}
			bool flag = EnableSearchConfigSettings.ActivateFeature(features, searchConfigurationSettingsFieldsFeatureId);
			if (flag)
			{
				flag = EnableSearchConfigSettings.ActivateFeature(features, searchConfigurationSettingsContentTypeFeatureId);
			}
			if (flag)
			{
				flag = EnableSearchConfigSettings.ActivateFeature(features, searchConfigurationSettingsListTemplateFeatureId);
			}
			if (flag)
			{
				flag = EnableSearchConfigSettings.ActivateFeature(features, searchConfigurationSettingsListFeatureId);
			}
		}
		else
		{
			ULS.SendTraceTag(2364742u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search config settings features are not installed.");
		}
	}
}
