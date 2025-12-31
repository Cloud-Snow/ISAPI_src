using System;
using System.Collections;
using System.Globalization;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class NoCrawlColumns : BasePublishingPage
{
	protected const string StrValidation = "CollectionValidation";

	protected Label nocrawlColumnMessage;

	protected Button btnSave;

	protected SPWeb contextWeb;

	protected SPFieldCollection fields;

	protected string sourceUrl;

	protected ArrayList orderedFields;

	protected override SPBasePermissions RightsRequired => SPBasePermissions.ManageWeb;

	[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		contextWeb = SPControl.GetContextWeb(Context);
		fields = contextWeb.Fields;
		sourceUrl = "settings.aspx";
		orderedFields = UnsecuredLayoutsPageBase.SortFields(fields, contextWeb.Locale);
		if (!base.IsPostBack)
		{
			RenderValidationField();
		}
	}

	private void RenderValidationField()
	{
		SPPageContentManager.RegisterHiddenField(Page, "CollectionValidation", GetFieldCollectValidationCookie());
	}

	protected static bool IsFieldCrawlable(SPField fld)
	{
		if (fld.Hidden)
		{
			return false;
		}
		if (!fld.Reorderable)
		{
			return false;
		}
		SPFieldType type = fld.Type;
		if (type == SPFieldType.Computed || type == SPFieldType.File || type == SPFieldType.Integer || type == SPFieldType.Recurrence || type == SPFieldType.CrossProjectLink || type == SPFieldType.AllDayEvent)
		{
			return false;
		}
		return true;
	}

	private string GetFieldCollectValidationCookie()
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (SPField field in fields)
		{
			stringBuilder.Append(field.Id.ToString("N", CultureInfo.InvariantCulture));
		}
		return fields.Count.ToString(CultureInfo.InvariantCulture) + "-" + stringBuilder.ToString().GetHashCode().ToString(CultureInfo.InvariantCulture);
	}

	protected void BtnSaveClick(object sender, EventArgs e)
	{
		if (!SPUtility.ValidateFormDigest() || !Page.IsPostBack)
		{
			throw new SecurityException(Resources.GetString("ErrorSecurityValidationFailed"));
		}
		string b = Page.Request.Form["CollectionValidation"];
		if (string.Equals(GetFieldCollectValidationCookie(), b))
		{
			string text = Page.Request.Form["NoCrawlColumns"];
			if (!string.IsNullOrEmpty(text))
			{
				string[] array = text.Split(',');
				for (int i = 0; i < array.Length; i = checked(i + 1))
				{
					bool flag = array[i] == "1";
					SPField sPField = (SPField)orderedFields[i];
					if (flag != sPField.NoCrawl && (!flag || IsFieldCrawlable(sPField)))
					{
						sPField.NoCrawl = flag;
						sPField.Update(pushChangesToLists: true);
					}
				}
			}
			SPUtility.Redirect(sourceUrl, SPRedirectFlags.RelativeToLayoutsPage | SPRedirectFlags.UseSource, Context);
		}
		else
		{
			nocrawlColumnMessage.Text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(Resources.GetString("ErrorSettingsPageConflict"));
			SPPageContentManager.RegisterStartupScript(Page, Page.GetType(), "ErrorScript", "ShowError();");
			RenderValidationField();
		}
	}
}
