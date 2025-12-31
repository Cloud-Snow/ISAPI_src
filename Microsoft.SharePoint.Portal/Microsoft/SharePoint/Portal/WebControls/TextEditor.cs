using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Infrastructure;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>Defines the text editor for the user.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[ValidationProperty("EditableText")]
public class TextEditor : Control, IPostBackDataHandler, IValidator
{
	/// <summary>Specifies the maximum number of characters that the text editor allows.</summary>
	public const int MaxTextSizeDefault = 50000;

	public const int nDefaultMaxHeightSize = 3;

	/// <summary>Specifies whether the size of the text is less than or equal to MaxTextSizeDefault.</summary>
	protected bool m_fIsValid = true;

	protected bool m_fReadOnly;

	protected int m_fTabIndex = -1;

	protected bool m_fSimpleTextOnly;

	protected bool m_fDynamicHeightSizing;

	protected int m_nMaxHeightSize = 3;

	/// <summary>Specifies the width of the table that contains the text editor window.</summary>
	public string TableWidth = string.Empty;

	internal Unit m_untEditorHeight = new Unit(300.0, UnitType.Pixel);

	internal Unit m_untEditorWidth = new Unit(600.0, UnitType.Pixel);

	internal bool m_bRestrictedMode;

	internal bool m_bUseDefaultHtml = true;

	/// <summary>Gets or sets the error message that appears above the text editor window.</summary>
	/// <returns>A string that represents the error message that appears above the text editor window.</returns>
	public string ErrorMessage
	{
		get
		{
			object obj = ViewState["ErrorMessage"];
			if (obj != null)
			{
				return (string)obj;
			}
			return null;
		}
		set
		{
			ViewState["ErrorMessage"] = value;
		}
	}

	public LocStringId ErrorMessageLocId
	{
		get
		{
			object obj = ViewState["ErrorMessageLocId"];
			if (obj != null)
			{
				return (LocStringId)obj;
			}
			return LocStringId.Null;
		}
		set
		{
			ViewState["ErrorMessageLocId"] = value;
			ErrorMessage = StringResourceManager.GetString(value);
		}
	}

	public int ErrorMessageLocIdNum
	{
		get
		{
			return (int)ErrorMessageLocId;
		}
		set
		{
			ErrorMessageLocId = (LocStringId)value;
		}
	}

	/// <summary>Gets or sets a value indicating whether the size of the text is less than or equal to MaxTextSizeDefault. The Validate method sets the IsValid property.</summary>
	/// <returns>true if the size of the text is less than or equal to MaxTextSizeDefault; otherwise, false.</returns>
	public bool IsValid
	{
		get
		{
			if (Visible)
			{
				return m_fIsValid;
			}
			return true;
		}
		set
		{
			m_fIsValid = value;
		}
	}

	public bool ReadOnly
	{
		get
		{
			return m_fReadOnly;
		}
		set
		{
			m_fReadOnly = value;
		}
	}

	public int TabIndex
	{
		get
		{
			return m_fTabIndex;
		}
		set
		{
			m_fTabIndex = value;
		}
	}

	/// <summary>Gets or sets the raw HTML to display in the Web browser for the user to edit.</summary>
	/// <returns>A string that represents the raw HTML to display in the Web browser for the user to edit.</returns>
	public string EditableText
	{
		get
		{
			object obj = ViewState["EditableText"];
			if (obj == null)
			{
				return string.Empty;
			}
			return SafeHtmlWrapper.MakeSafe((string)obj);
		}
		set
		{
			ViewState["EditableText"] = MakeTextSafe(value);
		}
	}

	public virtual bool SimpleTextOnly
	{
		get
		{
			return m_fSimpleTextOnly;
		}
		set
		{
			m_fSimpleTextOnly = value;
		}
	}

	public bool DynamicHeightSizing
	{
		get
		{
			return m_fDynamicHeightSizing;
		}
		set
		{
			m_fDynamicHeightSizing = value;
		}
	}

	public int MaxHeightSize
	{
		get
		{
			return m_nMaxHeightSize;
		}
		set
		{
			m_nMaxHeightSize = value;
		}
	}

	/// <summary>Gets or sets the height of the text editor.</summary>
	/// <returns>A System.Web.UI.WebControls.Unit that represents the height of the text editor.</returns>
	public Unit EditorHeight
	{
		get
		{
			return m_untEditorHeight;
		}
		set
		{
			m_untEditorHeight = value;
		}
	}

	/// <summary>Gets or sets the width of the text editor.</summary>
	/// <returns>A System.Web.UI.WebControls.Unit that represents the width of the text editor.</returns>
	public Unit EditorWidth
	{
		get
		{
			return m_untEditorWidth;
		}
		set
		{
			m_untEditorWidth = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether the text editor is in restricted mode. Restricted mode does not support the Copy, Cut, Paste, or Insert Image function.</summary>
	public bool RestrictedMode
	{
		get
		{
			return m_bRestrictedMode;
		}
		set
		{
			m_bRestrictedMode = value;
		}
	}

	internal bool UseDefaultHtml
	{
		get
		{
			return m_bUseDefaultHtml;
		}
		set
		{
			m_bUseDefaultHtml = value;
		}
	}

	/// <summary>Ensures that the size of the text does not exceed the maximum size limit of 50,000 HTML characters. The Validate method removes all script from the text before validating the size.</summary>
	public virtual void Validate()
	{
		m_fIsValid = true;
		if (Visible)
		{
			int webConfigEntryAsPositiveInt = AppInfo.GetWebConfigEntryAsPositiveInt("SpsTextEditMaxSizeInCharacters", 50000);
			if (EditableText != null && EditableText.Length > webConfigEntryAsPositiveInt)
			{
				m_fIsValid = false;
				ErrorMessage = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.MultPages_TextEditor_HtmlTextTooLong_Label), new object[1] { checked(EditableText.Length - webConfigEntryAsPositiveInt) });
			}
		}
	}

	/// <summary>Cleans text according to specifications, such as, removing all script and certain URLs.</summary>
	/// <returns>String. The modified text.</returns>
	/// <param name="strHtmlToFix">The text to be cleaned.</param>
	public static string MakeTextSafe(string strHtmlToFix)
	{
		string text = SafeHtmlWrapper.MakeSafe(strHtmlToFix);
		return text.Replace("&lt;script", "<span>&lt;</span>script").Replace("&lt;/script", "<span>&lt;</span>/script");
	}

	/// <summary>Initializes a new instance of the TextEditor class.</summary>
	public TextEditor()
	{
	}

	/// <param name="ea"></param>
	protected override void OnLoad(EventArgs ea)
	{
		base.OnLoad(ea);
		Page.RegisterRequiresPostBack(this);
	}

	/// <param name="ea"></param>
	protected override void OnPreRender(EventArgs ea)
	{
		base.OnPreRender(ea);
		CssRegistration.Register("forms.css");
		string key = "SPS_TextEditor_CheckForUnsafeImageUrls";
		if (!SPPageContentManager.IsStartupScriptRegistered(Page, key))
		{
			SPPageContentManager.RegisterStartupScript(Page, GetType(), key, "\r\nfunction RTE_WarnUserIfImageUrlNotSafe(strBaseElementID)\r\n{\r\n    var docEditor = RTE_GetEditorDocument(strBaseElementID);\r\n    if (docEditor != null)\r\n    {\r\n        if (RTE_ElementContainsImageWithUnsafeUrl(docEditor.body))\r\n        {\r\n            alert('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.MultPages_TextEditor_HtmlContainsImageWithUnsafeUrl_Label)) + "');\r\n            return true;\r\n        }\r\n    }\r\n    return false;\r\n}\r\nfunction RTE_ElementContainsImageWithUnsafeUrl(elemToCheck)\r\n{\r\n    if ((elemToCheck.tagName == 'IMG') && (!RTE_IsSafeUrl(elemToCheck.src)))\r\n    {\r\n        return true;\r\n    }\r\n    if (elemToCheck.childNodes.length > 0)\r\n    {\r\n        var iChild;\r\n        for (iChild = 0; iChild < elemToCheck.childNodes.length; iChild++)\r\n        {\r\n            if (RTE_ElementContainsImageWithUnsafeUrl(elemToCheck.childNodes[iChild]))\r\n            {\r\n                return true;\r\n            }\r\n        }\r\n    }\r\n    return false;\r\n}\r\nvar rgstrSafeProtocols = new Array('http:', 'https:', 'ftp:');\r\nfunction RTE_IsSafeUrl(strUrl)\r\n{\r\n    if (strUrl.indexOf(':') < 0)\r\n    {\r\n        return true;\r\n    }\r\n    var iProtocol;\r\n    for (iProtocol = 0; iProtocol < rgstrSafeProtocols.length; iProtocol++)\r\n    {\r\n        if (RTE_IsLeftMatch(strUrl, rgstrSafeProtocols[iProtocol]))\r\n        {\r\n            return true;\r\n        }\r\n    }\r\n    return false;\r\n}\r\nfunction RTE_IsLeftMatch(strMain, strToCompare)\r\n{\r\n    if (strMain.substr(0, strToCompare.length).toLowerCase() == strToCompare.toLowerCase())\r\n    {\r\n        return true;\r\n    }\r\n    return false;\r\n}\r\n");
		}
	}

	/// <param name="output"></param>
	protected override void Render(HtmlTextWriter output)
	{
		if (Visible)
		{
			output.Write("<textarea ");
			HttpEncodingUtility.HtmlAttributeEncode("id", ClientID.ToString(), output);
			HttpEncodingUtility.HtmlAttributeEncode("name", ClientID.ToString(), output);
			HttpEncodingUtility.HtmlAttributeEncode("style", string.Format(CultureInfo.CurrentCulture, "width: {0}; height: {1};", new object[2]
			{
				EditorWidth.ToString(CultureInfo.CurrentCulture),
				EditorHeight.ToString(CultureInfo.CurrentCulture)
			}), output);
			if (TabIndex != -1)
			{
				HttpEncodingUtility.HtmlAttributeEncode("tabindex", TabIndex.ToString(CultureInfo.InvariantCulture), output);
			}
			if (RestrictedMode)
			{
				HttpEncodingUtility.HtmlAttributeEncode("rows", "9", output);
			}
			output.Write(">");
			string text = (m_fSimpleTextOnly ? ((string)ViewState["EditableText"]) : EditableText);
			if (text == null || text.Trim().Length <= 0)
			{
				output.Write(SPHttpUtility.HtmlEncode(UseDefaultHtml ? "<div class=\"ms-WPBody\"></div>" : string.Empty));
			}
			else
			{
				output.Write(SPHttpUtility.HtmlEncode(text));
			}
			output.Write("</textarea>");
			output.Write(string.Format(CultureInfo.CurrentCulture, "<script>RTE_ConvertTextAreaToRichEdit(\"{0}\", {1}, true, \"\", \"{2}\", {5},{6}, {3}, {4}, {7}, \"Compatible\", \"{8}\", null, null, null, null);  </script>", ClientID.ToString(), RestrictedMode.ToString().ToLowerInvariant(), SiteInfo.GetSiteInfo().SiteUICulture.LCID.ToString(CultureInfo.CurrentCulture), m_fDynamicHeightSizing ? "true" : "false", m_nMaxHeightSize, m_fSimpleTextOnly ? "true" : "false", m_fReadOnly ? "false" : "true", "null", SPContext.Current.Web.ServerRelativeUrl));
		}
	}

	bool IPostBackDataHandler.LoadPostData(string postDataKey, NameValueCollection postCollection)
	{
		string text = postCollection[ClientID.ToString()];
		if (text != null)
		{
			bool result = StringSupport.StringCompareInvariantCulture(text, EditableText, ignoreCase: true) != 0;
			EditableText = text;
			return result;
		}
		return false;
	}

	void IPostBackDataHandler.RaisePostDataChangedEvent()
	{
	}
}
