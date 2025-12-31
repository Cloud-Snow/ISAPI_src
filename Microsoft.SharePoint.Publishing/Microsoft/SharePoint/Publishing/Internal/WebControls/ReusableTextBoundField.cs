using System.ComponentModel;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class ReusableTextBoundField : SPBoundField
{
	protected override Control GetChildControlInstance()
	{
		return new HyperLink();
	}

	protected override void ChildControlDataBinding(Control childControl, object dataItem, MemberDescriptor dataFieldPropertyDescriptor)
	{
		HyperLink hyperLink = (HyperLink)childControl;
		if (!(dataItem is SPDataSourceViewResultItem { ResultItem: SPListItem resultItem }))
		{
			return;
		}
		if (dataFieldPropertyDescriptor.Name == "DocIcon")
		{
			if (resultItem.FileSystemObjectType == SPFileSystemObjectType.Folder)
			{
				hyperLink.ImageUrl = HttpEncodingUtility.UrlPathEncode(SPUtility.GetServerRelativeUrlFromPrefixedUrl(SPUtility.SiteRelativeUrlPrefix + "_layouts/images/folder.gif"));
			}
			else if (resultItem.File != null)
			{
				hyperLink.ImageUrl = HttpEncodingUtility.UrlPathEncode(resultItem.File.IconUrl);
			}
			if (string.IsNullOrEmpty(hyperLink.ImageUrl))
			{
				hyperLink.ImageUrl = HttpEncodingUtility.UrlPathEncode(SPUtility.GetServerRelativeUrlFromPrefixedUrl(SPUtility.SiteRelativeUrlPrefix + "_layouts/images/icgen.gif"));
			}
		}
		else
		{
			string propertyValueAsHtml = GetPropertyValueAsHtml(dataItem, dataFieldPropertyDescriptor.Name);
			if (!string.IsNullOrEmpty(propertyValueAsHtml))
			{
				hyperLink.Text = SPHttpUtility.NoEncode(propertyValueAsHtml);
			}
		}
		if (resultItem.FileSystemObjectType == SPFileSystemObjectType.Folder)
		{
			string postBackEventReference = childControl.Page.ClientScript.GetPostBackEventReference(childControl.Page, "__POSTBACKPARAMETER__");
			hyperLink.Attributes.Add("onclick", "ListItemIcon_OnClick(this, '" + SPHttpUtility.EcmaScriptStringLiteralEncode(postBackEventReference) + "')");
			hyperLink.NavigateUrl = "#";
		}
	}
}
