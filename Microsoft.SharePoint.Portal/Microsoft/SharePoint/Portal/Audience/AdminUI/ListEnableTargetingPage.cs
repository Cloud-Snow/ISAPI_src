using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.WebControls.FieldTypes;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.Audience.AdminUI;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ListEnableTargetingPage : LayoutsPageBase
{
	private const string ReferrerViewstateKey = "__REFERER__";

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Microsoft.SharePoint.WebControls.InputFormCheckBox enableTargeting;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Button BtnCancel;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	protected Button BtnSave;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e">..</param>
	protected override void OnLoad(EventArgs e)
	{
		if (!Page.IsPostBack)
		{
			SPField targetingField = GetTargetingField();
			enableTargeting.Checked = targetingField != null;
			enableTargeting.Enabled = targetingField?.CanBeDeleted ?? true;
			ViewState["__REFERER__"] = ResourceFilePath.LayoutsPageUrlWithSubWeb("listedit.aspx") + "?List=" + SPContext.Current.List.ID.ToString("B");
		}
	}

	private static SPField GetTargetingField()
	{
		SPList list = SPContext.Current.List;
		SPField result = null;
		try
		{
			result = list.Fields[new Guid("61cbb965-1e04-4273-b658-eedaa662f48d")];
		}
		catch (ArgumentException)
		{
		}
		return result;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender">..</param>
	/// <param name="e">..</param>
	protected void BtnSave_Click(object sender, EventArgs e)
	{
		SPField targetingField = GetTargetingField();
		if (enableTargeting.Checked && targetingField == null)
		{
			string createFieldAsXml = SPFieldTargetTo.GetCreateFieldAsXml();
			SPList list = SPContext.Current.List;
			list.Fields.AddFieldAsXml(createFieldAsXml);
			list.Update();
		}
		else if (!enableTargeting.Checked && targetingField != null)
		{
			SPList list2 = SPContext.Current.List;
			list2.Fields.Delete(targetingField.InternalName);
			list2.Update();
		}
		Redirect();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="sender">..</param>
	/// <param name="e">..</param>
	protected void BtnCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	private void Redirect()
	{
		string text = (string)ViewState["__REFERER__"];
		if (string.IsNullOrEmpty(text))
		{
			text = SPContext.Current.List.DefaultViewUrl;
		}
		SPUtility.Redirect(text, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public ListEnableTargetingPage()
	{
	}
}
