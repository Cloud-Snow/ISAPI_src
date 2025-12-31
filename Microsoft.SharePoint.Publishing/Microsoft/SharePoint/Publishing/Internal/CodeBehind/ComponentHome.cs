using System;
using System.Linq;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class ComponentHome : BasePublishingPage
{
	internal string DefaultComponent { get; set; }

	internal string AdditionalQuerystring { get; set; }

	protected override SPBasePermissions RightsRequired => CommonUtilities.DesignerRequiredRightsMask;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		if (ComponentRibbonHelper.IsPageLayout(Page.Request.QueryString["Url"], out var associatedContentTypeFieldValue))
		{
			DefaultComponent = "PageFields";
			ComponentRibbonHelper.PageFieldsGalleryButtonList pageFieldsGalleryButtonListForContentTypeId = ComponentRibbonHelper.GetPageFieldsGalleryButtonListForContentTypeId(associatedContentTypeFieldValue.Id);
			ComponentRibbonHelper.PageFieldsGalleryButtonInfo pageFieldsGalleryButtonInfo = pageFieldsGalleryButtonListForContentTypeId.buttonInfoList.First();
			AdditionalQuerystring = "FieldName=" + SPHttpUtility.UrlKeyValueEncode(pageFieldsGalleryButtonInfo.buttonLabelText);
		}
		else
		{
			DefaultComponent = "TopNavigationNoFlyoutWithStartNode";
		}
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		string keyOrValueToEncode = Page.Request.QueryString["Url"];
		string text = "ComponentConfigureControls.aspx?ComponentName=" + DefaultComponent + "&Url=" + SPHttpUtility.UrlKeyValueEncode(keyOrValueToEncode);
		if (!string.IsNullOrEmpty(AdditionalQuerystring))
		{
			text = text + "&" + AdditionalQuerystring;
		}
		SPUtility.Redirect(text, SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
	}
}
