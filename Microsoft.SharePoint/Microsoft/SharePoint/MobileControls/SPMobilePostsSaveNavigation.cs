using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a clickable control on a "create post" form, for a mobile blog site, that saves the post, but does not publish it.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobilePostsSaveNavigation : SPMobileSaveNavigation
{
	private string m_folderUrl;

	/// <summary>Gets the URL of the page that opens, following the save operation, when a user clicks the save post control.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the blog site page that opens when the save operation completes.</returns>
	public override string RedirectUrl
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			string pageFileName = "bloghome.aspx";
			return SPMobileUtility.GetPageUrl(pageFileName, Web);
		}
	}

	private string PictureFolderServerRelativeUrl
	{
		get
		{
			if (m_folderUrl == null)
			{
				string text = null;
				foreach (SPList list in SPContext.Current.Web.Lists)
				{
					if (list.BaseTemplate == SPListTemplateType.PictureLibrary)
					{
						text = list.RootFolderUrl;
						break;
					}
				}
				if (!string.IsNullOrEmpty(text))
				{
					m_folderUrl = text;
				}
			}
			return m_folderUrl;
		}
	}

	public override bool TrySaveItem()
	{
		bool flag = false;
		SPFile sPFile = null;
		if (SPMobileUtility.FindControl("__Mobile_FileUpload", base.Form) is SPMobileFileUploadBrowser sPMobileFileUploadBrowser && !string.IsNullOrEmpty(sPMobileFileUploadBrowser.InputFileControl.Value))
		{
			HtmlInputFile inputFileControl = sPMobileFileUploadBrowser.InputFileControl;
			sPFile = SPMobileUtility.UploadFile(Web, PictureFolderServerRelativeUrl, inputFileControl);
			if (sPFile != null)
			{
				flag = true;
			}
		}
		uint num = 0u;
		foreach (SPMobileBaseFieldControl item in FieldControlCollection)
		{
			num++;
			if (ListItem != null && !item.ReadOnly)
			{
				object value = item.PostValue;
				if (SPUtilityInternal.StsCompareStrings(item.ID, "Body") && flag)
				{
					string text = SPMobileUtility.GenerateInternalUrl(sPFile.ServerRelativeUrl);
					string text2 = Convert.ToString(item.Value, CultureInfo.InvariantCulture);
					text2 += "<br />";
					text2 += SPResource.GetString("MoblogPhotoLabel");
					string text3 = text2;
					text2 = text3 + "<a href=\"" + text + "\">" + sPFile.Name + "</a>";
					value = text2;
				}
				ListItem[item.ID] = value;
			}
		}
		ListItem.Update();
		return true;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobilePostsSaveNavigation" /> class. </summary>
	public SPMobilePostsSaveNavigation()
	{
	}
}
