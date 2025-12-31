using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class AddServerNameMappings : SearchApplicationAdminPageBase
{
	protected PageLevelError pageLevelError;

	protected Literal pageTitle;

	protected Literal pageHeader;

	protected InputFormTextBox indexAddressTextBox;

	protected InputFormTextBox displayAddressTextBox;

	protected InputFormCustomValidator validateSourceUrl;

	protected InputFormCustomValidator validateTargetUrl;

	private void Page_PreRender(object sender, EventArgs e)
	{
		indexAddressTextBox.Focus();
		string text = base.Request.QueryString["source"];
		if (string.IsNullOrEmpty(text))
		{
			string text2 = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }));
			pageTitle.Text = text2;
			pageHeader.Text = text2;
			if (!base.IsPostBack)
			{
				string text3 = base.Request.QueryString["addsource"];
				if (!string.IsNullOrEmpty(text3))
				{
					indexAddressTextBox.Text = text3;
				}
				string text4 = base.Request.QueryString["addtarget"];
				if (!string.IsNullOrEmpty(text4))
				{
					displayAddressTextBox.Text = text4;
				}
			}
			return;
		}
		pageTitle.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_EditPageTitle_Text);
		pageHeader.Text = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_EditPageTitle_Text);
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		if (searchServiceApplication == null)
		{
			SPUtility.Redirect("error.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current, "ErrorText=" + SPEncode.UrlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAppNotSelectedException)));
			return;
		}
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(searchServiceApplication);
		CrawlMapping crawlMapping = null;
		try
		{
			crawlMapping = content.CrawlMappings[new Uri(text)];
		}
		catch (ArgumentException)
		{
			pageLevelError.EncodedErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_MappingNotFound_Error);
			return;
		}
		catch (KeyNotFoundException)
		{
			pageLevelError.EncodedErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_MappingNotFound_Error);
			return;
		}
		indexAddressTextBox.Text = crawlMapping.Source.ToString();
		displayAddressTextBox.Text = crawlMapping.Target.ToString();
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (!Page.IsValid || !MappingSourceValidation() || !MappingTargetValidation())
		{
			return;
		}
		string text = base.Request.QueryString["source"];
		SearchServiceApplication searchServiceApplication = GetCurrentSearchApplication(cached: false);
		if (searchServiceApplication == null)
		{
			SPUtility.Redirect("error.aspx", SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current, "ErrorText=" + SPEncode.UrlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSSPSettings_SSPNotCreated_Error)));
			return;
		}
		Microsoft.Office.Server.Search.Administration.Content content = new Microsoft.Office.Server.Search.Administration.Content(searchServiceApplication);
		if (string.IsNullOrEmpty(text))
		{
			try
			{
				content.CrawlMappings.Create(new Uri(indexAddressTextBox.Text), new Uri(displayAddressTextBox.Text));
			}
			catch (ArgumentException)
			{
				validateSourceUrl.IsValid = false;
				validateSourceUrl.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_DuplicateIndexAddress_Error);
				return;
			}
		}
		else
		{
			Uri uri = new Uri(indexAddressTextBox.Text);
			Uri uri2 = new Uri(displayAddressTextBox.Text);
			CrawlMapping crawlMapping = null;
			try
			{
				crawlMapping = content.CrawlMappings[new Uri(text)];
			}
			catch (ArgumentException)
			{
				pageLevelError.EncodedErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_MappingNotFound_Error);
				return;
			}
			catch (KeyNotFoundException)
			{
				pageLevelError.EncodedErrorText = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_MappingNotFound_Error);
				return;
			}
			if (!crawlMapping.Source.Equals(uri) || !crawlMapping.Target.Equals(uri2))
			{
				crawlMapping.Delete();
				try
				{
					content.CrawlMappings.Create(uri, uri2);
				}
				catch (InvalidOperationException)
				{
					validateSourceUrl.IsValid = false;
					validateSourceUrl.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_DuplicateIndexAddress_Error);
					return;
				}
			}
		}
		SPUtility.Redirect(FormatPageUrlWithSSAId("listservernamemappings.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		SPUtility.Redirect(FormatPageUrlWithSSAId("listservernamemappings.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}

	protected bool MappingSourceValidation()
	{
		Uri result = null;
		if (!Uri.TryCreate(indexAddressTextBox.Text.TrimEnd('/', '\\'), UriKind.Absolute, out result))
		{
			validateSourceUrl.IsValid = false;
			return false;
		}
		return true;
	}

	protected bool MappingTargetValidation()
	{
		Uri result = null;
		if (!Uri.TryCreate(displayAddressTextBox.Text.TrimEnd('/', '\\'), UriKind.Absolute, out result))
		{
			validateTargetUrl.IsValid = false;
			return false;
		}
		Uri obj = new Uri(indexAddressTextBox.Text.TrimEnd('/', '\\'));
		if (result.Equals(obj))
		{
			validateTargetUrl.IsValid = false;
			validateTargetUrl.ErrorMessage = Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddServerNameMapping_SourceEqualsTarget_Error);
			return false;
		}
		return true;
	}
}
