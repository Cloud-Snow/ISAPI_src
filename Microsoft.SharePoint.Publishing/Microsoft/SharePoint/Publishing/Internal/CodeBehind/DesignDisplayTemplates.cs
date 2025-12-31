using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Publishing.Design;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class DesignDisplayTemplates : DesignPage
{
	protected XsltListViewWebPart displayTemplatesWP;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		ComponentRibbonHelper.RegisterHtmlDesignerClientScript(Page);
		base.SubTitle = Resources.GetString("HtmlDesignManagerDisplayTemplatesTitle");
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		listGallery = SPContext.Current.Site.RootWeb.GetCatalog(SPListTemplateType.MasterPageCatalog);
		SPView view = null;
		GetGalleryView("HtmlDesignViewNameDesignTemplates", out view, out var _);
		string query = "<OrderBy><FieldRef Name=\"" + listGallery.Fields[SPBuiltInFieldId.ContentType].InternalName + "\" /><FieldRef Name=\"" + listGallery.Fields[SPBuiltInFieldId.LinkFilename].InternalName + "\" /></OrderBy>" + FeatureHandler.GenerateCAMLWhereClause(new string[2]
		{
			FeatureHandler.GetCAMLQueryExpressionToIncludeContentType(DisplayTemplateContentTypeId.DisplayBase),
			FeatureHandler.GetCAMLQueryExpressionToExcludeContentType(ResourceFileType.SearchAdmin, "TemplateContentType_Code_Name")
		});
		view.Query = query;
		HttpUrlBuilder httpUrlBuilder = new HttpUrlBuilder(base.Web.Url);
		HttpUrlPathBuilder path = httpUrlBuilder.Path;
		path.Segments.Add("_catalogs");
		path.Segments.Add("masterpage");
		DesignPage.ConfigureXlvWebPart(displayTemplatesWP, listGallery, view);
	}
}
