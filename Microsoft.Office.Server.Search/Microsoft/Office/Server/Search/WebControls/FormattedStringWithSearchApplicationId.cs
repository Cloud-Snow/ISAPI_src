using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Text.RegularExpressions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class FormattedStringWithSearchApplicationId : SPControl
{
	private string m_formatText;

	private bool m_appName;

	public string FormatText
	{
		get
		{
			return m_formatText;
		}
		set
		{
			m_formatText = value;
		}
	}

	public bool UseSearchApplicationName
	{
		get
		{
			return m_appName;
		}
		set
		{
			m_appName = value;
		}
	}

	[Category("Appearance")]
	[DefaultValue("SPEncodeMethod.HtmlEncode")]
	public SPEncodeMethod EncodeMethod
	{
		get
		{
			if (ViewState["EncodeMethod"] == null)
			{
				return SPEncodeMethod.HtmlEncode;
			}
			return (SPEncodeMethod)ViewState["EncodeMethod"];
		}
		set
		{
			ViewState["EncodeMethod"] = value;
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter output)
	{
		if (!string.IsNullOrEmpty(FormatText))
		{
			Guid currentSearchApplicationId = SearchApplicationAdminPageBase.GetCurrentSearchApplicationId(HttpContext.Current.Request);
			string valueToEncode = string.Empty;
			if (UseSearchApplicationName)
			{
				SearchServiceApplication currentSearchApplication = SearchApplicationAdminPageBase.GetCurrentSearchApplication(HttpContext.Current.Request, cached: false);
				valueToEncode = currentSearchApplication.Name;
			}
			else if (Guid.Empty != currentSearchApplicationId)
			{
				valueToEncode = currentSearchApplicationId.ToString();
			}
			string[] args = new string[1] { SPHttpUtility.HtmlEncode(valueToEncode) };
			string text = null;
			switch (EncodeMethod)
			{
			case SPEncodeMethod.NoEncode:
				text = FormatText;
				break;
			case SPEncodeMethod.HtmlEncode:
				text = SPHttpUtility.HtmlEncode(FormatText);
				break;
			case SPEncodeMethod.HtmlEncodeAllowSimpleTextFormatting:
				text = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(FormatText);
				break;
			case SPEncodeMethod.EcmaScriptStringLiteralEncode:
				text = SPHttpUtility.EcmaScriptStringLiteralEncode(FormatText);
				break;
			}
			string empty = string.Empty;
			try
			{
				empty = string.Format(CultureInfo.InvariantCulture, text, args);
			}
			catch (FormatException)
			{
				empty = string.Format(CultureInfo.InvariantCulture, EscapeForStringFormat(text), args);
			}
			output.Write(empty);
		}
	}

	private string EscapeForStringFormat(string str)
	{
		Regex regex = new Regex("({(?![0-9]+})|(?<!{[0-9]+)})");
		return regex.Replace(str, "$1$1");
	}

	public FormattedStringWithSearchApplicationId()
	{
	}
}
