using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CreateWorkbook : LayoutsPageBase
{
	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxName;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxTitle;

	protected Microsoft.SharePoint.WebControls.InputFormTextBox TextBoxDescription;

	protected Microsoft.SharePoint.WebControls.InputFormCustomValidator PageLevelError;

	protected DropDownList CategoryDropDown;

	protected DropDownList StatusDropDown;

	protected PeopleEditor ReportOwner;

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
	protected override void OnPreRender(EventArgs e)
	{
		if (!Page.IsPostBack)
		{
			string value = SPRequestParameterUtility.GetValue<string>(Page.Request, "Source");
			string value2 = ((!string.IsNullOrEmpty(value) && SPUtility.RedirectValidate(value, Context)) ? value : ((!(Page.Request.UrlReferrer != null) || !SPUtility.RedirectValidate(Page.Request.UrlReferrer.AbsoluteUri, Context)) ? SPContext.Current.Web.Url : Page.Request.UrlReferrer.AbsoluteUri));
			ViewState["Referrer"] = value2;
		}
		SPContext current = SPContext.Current;
		HttpContext current2 = HttpContext.Current;
		current.Web.AllowUnsafeUpdates = true;
		SPFolder folder = current.Web.GetFolder(SPRequestParameterUtility.GetValue<string>(current2.Request, "RootFolder"));
		string uniqueFilenameForDisplay = GetUniqueFilenameForDisplay(folder);
		TextBoxName.Text = uniqueFilenameForDisplay;
		base.OnPreRender(e);
	}

	private static string GetUniqueFilenameForDisplay(SPFolder folder)
	{
		string text = StringResourceManager.GetString(LocStringId.NewWorkbookDefaultFilename);
		int num = 1;
		string fileUrl = folder.Url + "/" + text + num.ToString(CultureInfo.InvariantCulture) + ".xlsx";
		while (FileExists(folder, fileUrl))
		{
			num = checked(num + 1);
			fileUrl = folder.Url + "/" + text + num.ToString(CultureInfo.InvariantCulture) + ".xlsx";
		}
		return text + num.ToString(CultureInfo.InvariantCulture);
	}

	private static bool FileExists(SPFolder folder, string fileUrl)
	{
		bool result = false;
		foreach (SPFile file in folder.Files)
		{
			if (string.Compare(file.Url, fileUrl, StringComparison.OrdinalIgnoreCase) == 0)
			{
				result = true;
				break;
			}
		}
		return result;
	}

	protected void ButtonOk_Click(object sender, EventArgs e)
	{
		try
		{
			SPContext current = SPContext.Current;
			HttpContext current2 = HttpContext.Current;
			current.Web.AllowUnsafeUpdates = true;
			string path = SPUtility.GetVersionedGenericSetupPath("Template", current.Web.Site.CompatibilityLevel) + "\\Features\\BizAppsCTypes\\Template.xlsx";
			FileStream fileStream = new FileStream(path, FileMode.Open, FileAccess.Read);
			BinaryReader binaryReader = new BinaryReader(fileStream);
			byte[] file = binaryReader.ReadBytes(checked((int)fileStream.Length));
			SPContentTypeId contentTypeId = new SPContentTypeId("0x01010058DDEB47312E4967BFC1576B96E8C3D4");
			SPContentTypeId id = current.List.ContentTypes.BestMatch(contentTypeId);
			string name = current.List.ContentTypes[id].Name;
			string value = id.ToString();
			SPFolder folder = current.Web.GetFolder(SPRequestParameterUtility.GetValue<string>(current2.Request, "RootFolder"));
			string urlOfFile = folder.Url + "/" + TextBoxName.Text + ".xlsx";
			SPFile sPFile = folder.Files.Add(urlOfFile, file);
			sPFile.Item["ContentType"] = name;
			sPFile.Item["ContentTypeId"] = value;
			sPFile.Item["Title"] = TextBoxTitle.Text;
			sPFile.Item["ReportDescription"] = TextBoxDescription.Text;
			sPFile.Item["ReportCategory"] = CategoryDropDown.SelectedValue;
			sPFile.Item["ReportStatus"] = StatusDropDown.SelectedValue;
			ReportOwner.Validate();
			if (ReportOwner.IsValid && ReportOwner.ResolvedEntities.Count > 0)
			{
				PickerEntity pickerEntity = (PickerEntity)ReportOwner.ResolvedEntities[0];
				if (pickerEntity.EntityData.Contains("SPUserID"))
				{
					sPFile.Item["ReportOwner"] = pickerEntity.EntityData["SPUserID"];
				}
			}
			sPFile.Item.Update();
			Redirect();
		}
		catch (ArgumentException ex)
		{
			PageLevelError.ErrorMessage = ex.Message;
			PageLevelError.IsValid = false;
		}
	}

	protected void ButtonCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	private void Redirect()
	{
		if (!SPUtility.Redirect(ViewState["Referrer"].ToString(), SPRedirectFlags.DoNotEncodeUrl, Context))
		{
			ULS.SendTraceTag(947348344u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Unexpected, "why does redirect fail!, url: {0}", ViewState["Referrer"].ToString());
		}
	}
}
