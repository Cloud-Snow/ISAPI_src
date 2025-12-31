using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Taxonomy.ContentTypeSync;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Taxonomy.OM.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class ManageCTPublishing : LayoutsPageBase
{
	private const string confirmSetScriptKey = "ConfirmSet";

	/// <summary>Reserved for internal use.</summary>
	protected InputFormSection actionSection;

	/// <summary>Reserved for internal use.</summary>
	protected RadioButton publishButton;

	/// <summary>Reserved for internal use.</summary>
	protected RadioButton unpublishButton;

	/// <summary>Reserved for internal use.</summary>
	protected RadioButton republishButton;

	/// <summary>Reserved for internal use.</summary>
	protected Literal titleAreaTitle;

	/// <summary>Reserved for internal use.</summary>
	protected Literal labelLastDate;

	protected Button okButton;

	private string currentRedirectUrl;

	private ContentTypePublisher publisher;

	private SPContentType contentType;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.AddAndCustomizePages;

	protected string CurrentRedirectUrl
	{
		get
		{
			if (string.IsNullOrEmpty(currentRedirectUrl))
			{
				currentRedirectUrl = SPRequestParameterUtility.GetValue<string>(base.Request, "Source");
			}
			return currentRedirectUrl;
		}
	}

	private ContentTypePublisher Publisher
	{
		get
		{
			if (publisher == null)
			{
				publisher = new ContentTypePublisher(base.Site);
			}
			return publisher;
		}
	}

	private SPContentType CurrentContentType
	{
		get
		{
			if (contentType == null)
			{
				string value = SPRequestParameterUtility.GetValue<string>(base.Request, "ctype");
				SPContentTypeId id = new SPContentTypeId(value);
				contentType = base.Web.ContentTypes[id];
			}
			return contentType;
		}
	}

	/// <summary>Reserved for internal use.</summary>
	protected ManageCTPublishing()
	{
		base.RightsCheckMode = RightsCheckModes.OnPreInit;
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="e"></param>
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		if (Page.IsPostBack)
		{
			return;
		}
		titleAreaTitle.Text = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("ManageCTPublishPageTitle", CurrentContentType.Name));
		bool flag = ContentTypePublisher.GetAndValidateContentTypeWithDependents(CurrentContentType) == null;
		if (flag)
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, typeof(ManageCTPublishing), "CTPublishWarning", GetLocalTermSetWarningScript());
		}
		if (Publisher.IsPublished(CurrentContentType))
		{
			unpublishButton.Enabled = true;
			unpublishButton.Checked = false;
			republishButton.Enabled = !flag;
			republishButton.Checked = !flag;
			publishButton.Enabled = false;
			publishButton.Checked = false;
		}
		else
		{
			unpublishButton.Enabled = false;
			unpublishButton.Checked = false;
			republishButton.Enabled = false;
			republishButton.Checked = false;
			publishButton.Enabled = !flag;
			publishButton.Checked = !flag;
		}
		DateTime lastPublishedDate = Publisher.GetLastPublishedDate(CurrentContentType);
		string text = string.Empty;
		if (lastPublishedDate > DateTime.MinValue)
		{
			text = lastPublishedDate.ToString(CultureInfo.CurrentUICulture);
		}
		labelLastDate.Text = SPHttpUtility.HtmlEncode(Resources.GetFormattedString("ManageCTPublishPageLabelLastDate", text));
		if (ContentTypePublisher.IsDocumentSetContentType(CurrentContentType))
		{
			if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, "ConfirmSet"))
			{
				SPPageContentManager.RegisterClientScriptBlock(Page, Page.GetType(), "ConfirmSet", GenerateConfirmScript());
			}
			okButton.OnClientClick = "return ConfirmContentTypeSet();";
		}
	}

	/// <summary>Reserved for internal use.</summary>
	/// <param name="sender"></param>
	/// <param name="e"></param>
	protected void OkButton_Click(object sender, EventArgs e)
	{
		SPUtility.ValidateFormDigest();
		try
		{
			if (publishButton.Checked && publishButton.Enabled)
			{
				Publisher.Publish(CurrentContentType);
			}
			else if (republishButton.Checked && republishButton.Enabled)
			{
				Publisher.Publish(CurrentContentType);
			}
			else if (unpublishButton.Checked && unpublishButton.Enabled)
			{
				Publisher.Unpublish(CurrentContentType);
			}
			if (string.IsNullOrEmpty(CurrentRedirectUrl))
			{
				SPUtility.Redirect("ManageContentType.aspx", SPRedirectFlags.RelativeToLayoutsPage, Context, "ctype=" + SPHttpUtility.UrlKeyValueEncode(CurrentContentType.Id.ToString()));
			}
			else
			{
				SPUtility.Redirect(CurrentRedirectUrl, SPRedirectFlags.Default, Context);
			}
		}
		catch (ContentTypeSyndicationException ex)
		{
			ULS.SendTraceTag(1718235764u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "A user failed to publish or unpublish a content type {0}", ex.ToString());
			throw new SPException(ex.Message);
		}
	}

	private static string GetLocalTermSetWarningScript()
	{
		return "\r\n        _spBodyOnLoadFunctionNames.push('ErrorCTContainsLocalTermSet');\r\n        function ErrorCTContainsLocalTermSet()\r\n        {\r\n            alert('" + SPEncode.HtmlEncode(SPEncode.ScriptEncode(Resources.GetFormattedString("ContentTypeContainsLocalTermSets"))) + "');\r\n        }\r\n    ";
	}

	private string GenerateConfirmScript()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("\r\n        function ConfirmContentTypeSet() {\r\n            if(document.getElementById(\"");
		stringBuilder.Append(unpublishButton.ClientID);
		stringBuilder.Append("\").checked) \r\n                return confirm(\"");
		stringBuilder.Append(Resources.GetString("ConfirmUnpublishingContentTypeSet"));
		stringBuilder.Append("\"); \r\n            else\r\n                return confirm(\"");
		stringBuilder.Append(Resources.GetString("ConfirmPublishingContentTypeSet"));
		stringBuilder.Append("\"); \r\n        } \r\n        ");
		return stringBuilder.ToString();
	}
}
