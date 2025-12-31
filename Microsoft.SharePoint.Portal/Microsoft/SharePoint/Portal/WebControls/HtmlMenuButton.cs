using System;
using System.Collections;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

/// <summary>The Web Form Control that that instantiates an instance of a menu template.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class HtmlMenuButton : WebControl
{
	private bool m_fUseWSSMenu;

	private string m_strMenuID;

	private string m_strItemID;

	private string m_strDefaultURL;

	private string m_strImageURL;

	private string m_strText;

	private Hashtable m_dicParameters;

	private StringCollection m_rgDisableItems;

	private string m_strClickThruURL;

	private string m_strLinkID;

	private string m_strDisplayHtml;

	private bool m_fIsNarrow;

	/// <summary>Specifies a value indicating whether script contained in the data is accepted or rejected.</summary>
	public bool AllowScriptInUrl;

	/// <summary>Gets or sets the client-side identifier for the menu associated with this menu button.</summary>
	/// <returns>A string that represents the client-side identifier for the menu associated with this menu button.</returns>
	public string MenuID
	{
		get
		{
			return m_strMenuID;
		}
		set
		{
			m_strMenuID = value;
		}
	}

	public string ItemID
	{
		get
		{
			return m_strItemID;
		}
		set
		{
			m_strItemID = value;
		}
	}

	public bool UseWSSMenu
	{
		get
		{
			return m_fUseWSSMenu;
		}
		set
		{
			m_fUseWSSMenu = value;
		}
	}

	/// <summary>Gets or sets the default URL for each menu item that does not have a URL in the menu item template.</summary>
	/// <returns>A string that represents the default URL for each menu item that does not have a URL in the menu item template.</returns>
	public string DefaultURL
	{
		get
		{
			return m_strDefaultURL;
		}
		set
		{
			m_strDefaultURL = value;
		}
	}

	/// <summary>Gets or sets the URL of the image contained in the link.</summary>
	/// <returns>A string that represents the URL of the image contained in the link.</returns>
	public string ImageURL
	{
		get
		{
			return m_strImageURL;
		}
		set
		{
			m_strImageURL = value;
		}
	}

	/// <summary>Gets or sets the label that appears in the link contained in the menu button.</summary>
	/// <returns>A string that represents the label that appears in the link contained in the menu button.</returns>
	public string Text
	{
		get
		{
			if (m_strText == null)
			{
				return string.Empty;
			}
			return m_strText;
		}
		set
		{
			m_strText = value;
		}
	}

	/// <summary>Gets the hash table containing the name/value pairs for the menu items.</summary>
	/// <returns>System.Collections.Hashtable. The hash table containing the name/value pairs for the menu items.</returns>
	public Hashtable Parameters => m_dicParameters;

	/// <summary>Gets a string collection containing a list of menu item identifiers that are disabled.</summary>
	/// <returns>A System.Collections.Specialized.StringCollection containing a list of menu item identifiers that are disabled.</returns>
	public StringCollection DisableItems => m_rgDisableItems;

	/// <summary>Gets or sets the URL of the link.</summary>
	/// <returns>A string that represents the URL of the link.</returns>
	public string ClickThruURL
	{
		get
		{
			return m_strClickThruURL;
		}
		set
		{
			m_strClickThruURL = value;
		}
	}

	/// <summary>Gets or sets the client-side identifier for the URL that is rendered for the ClickThruURL property.</summary>
	/// <returns>A string that represents the client-side identifier for the URL that is rendered for the ClickThruURL property. </returns>
	public string LinkID
	{
		get
		{
			return m_strLinkID;
		}
		set
		{
			m_strLinkID = value;
		}
	}

	/// <summary>Gets or sets the actual HTML that is displayed.</summary>
	/// <returns>A string that represents the actual HTML that is displayed.</returns>
	public string DisplayHtml
	{
		get
		{
			return m_strDisplayHtml;
		}
		set
		{
			m_strDisplayHtml = value;
		}
	}

	/// <summary>Gets or sets a value indicating whether the width of the menu button is set to the maximum width available on the screen or to the minimum width.</summary>
	/// <returns>true if the menu button is as narrow as possible; otherwise, false.</returns>
	public bool IsNarrow
	{
		get
		{
			return m_fIsNarrow;
		}
		set
		{
			m_fIsNarrow = value;
		}
	}

	/// <summary>Initializes a new instance of the HtmlMenuButton class.</summary>
	public HtmlMenuButton()
	{
		m_dicParameters = new Hashtable();
		m_rgDisableItems = new StringCollection();
		m_fIsNarrow = false;
	}

	/// <param name="output"></param>
	protected void RenderParameters(HtmlTextWriter output)
	{
		if (Parameters.Count == 0)
		{
			output.Write("null");
			return;
		}
		StringBuilder stringBuilder = new StringBuilder(1024);
		StringBuilder stringBuilder2 = new StringBuilder(1024);
		stringBuilder.Append("new Array(");
		stringBuilder2.Append("new Array(");
		int num = 0;
		foreach (string key in Parameters.Keys)
		{
			if (num != 0)
			{
				stringBuilder.Append(",");
				stringBuilder2.Append(",");
			}
			stringBuilder.Append("'" + SPHttpUtility.EcmaScriptStringLiteralEncode(key) + "'");
			stringBuilder2.Append("'" + SPHttpUtility.EcmaScriptStringLiteralEncode(Parameters[key].ToString()) + "'");
			num = checked(num + 1);
		}
		stringBuilder.Append(")");
		stringBuilder2.Append(")");
		output.Write("new Array(");
		output.Write(stringBuilder.ToString());
		output.Write(",");
		output.Write(stringBuilder2.ToString());
		output.Write(")");
	}

	/// <param name="output"></param>
	protected void RenderDisableItems(HtmlTextWriter output)
	{
		if (DisableItems.Count == 0)
		{
			output.Write("null");
			return;
		}
		StringBuilder stringBuilder = new StringBuilder(1024);
		stringBuilder.Append("new Array(");
		int num = 0;
		StringEnumerator enumerator = DisableItems.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				if (num != 0)
				{
					stringBuilder.Append(",");
				}
				stringBuilder.Append("'" + SPHttpUtility.EcmaScriptStringLiteralEncode(current) + "'");
				num = checked(num + 1);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		stringBuilder.Append(")");
		output.Write(stringBuilder.ToString());
	}

	/// <param name="output"></param>
	protected void RenderMenuParameters(HtmlTextWriter output)
	{
		output.Write("(event, '");
		output.Write(SPHttpUtility.EcmaScriptStringLiteralEncode(MenuID));
		output.Write("', '");
		output.Write(SPHttpUtility.EcmaScriptStringLiteralEncode(DefaultURL));
		output.Write("', ");
		RenderParameters(output);
		output.Write(", ");
		RenderDisableItems(output);
		output.Write(")");
	}

	public string RenderAsHtml()
	{
		StringBuilder stringBuilder = new StringBuilder(1024);
		StringWriter writer = new StringWriter(stringBuilder, CultureInfo.CurrentCulture);
		HtmlTextWriter writer2 = new HtmlTextWriter(writer);
		Render(writer2);
		return stringBuilder.ToString();
	}

	/// <param name="output"></param>
	/// <param name="fEscape"></param>
	protected void RenderID(HtmlTextWriter output, bool fEscape)
	{
		string text = "MenuButton";
		if (ClientID != null)
		{
			text = ClientID.ToString();
		}
		else if (ID != null)
		{
			text = ID.ToString();
		}
		if (fEscape)
		{
			output.Write(SPHttpUtility.EcmaScriptStringLiteralEncode(text));
			return;
		}
		output.Write("\"");
		HttpEncodingUtility.HtmlAttributeEncode(text, output);
		output.Write("\"");
	}

	/// <param name="output"></param>
	protected void RenderLink(HtmlTextWriter output)
	{
		if (string.IsNullOrEmpty(DisplayHtml))
		{
			if (!string.IsNullOrEmpty(ImageURL))
			{
				output.Write("<img border=\"0\" ");
				HttpEncodingUtility.HtmlUrlAttributeEncode("src", ImageURL, output);
				output.Write(">&nbsp;");
			}
			if (!string.IsNullOrEmpty(ClickThruURL))
			{
				output.Write("<a ");
				if (LinkID != null && LinkID.Trim().Length > 0)
				{
					HttpEncodingUtility.HtmlAttributeEncode("id", LinkID, output);
				}
				output.Write(' ');
				output.Write("href");
				output.Write("=\"");
				if (AllowScriptInUrl)
				{
					HttpEncodingUtility.HtmlAttributeEncode(ClickThruURL, output);
				}
				else
				{
					SPHttpUtility.HtmlUrlAttributeEncode(ClickThruURL, output);
				}
				output.Write('"');
				if (!string.IsNullOrEmpty(ToolTip))
				{
					HttpEncodingUtility.HtmlAttributeEncode("title", ToolTip, output);
				}
				output.Write(">");
			}
			if (!string.IsNullOrEmpty(Text))
			{
				output.Write(SPHttpUtility.HtmlEncode(Text));
			}
			if (!string.IsNullOrEmpty(ClickThruURL))
			{
				output.Write("</a>");
			}
		}
		else
		{
			output.Write(DisplayHtml);
		}
	}

	/// <param name="output"></param>
	protected override void Render(HtmlTextWriter output)
	{
		if (!SearchCommon.IsIE5Plus(HttpContext.Current.Request.Browser) && !SearchCommon.IsSafari(HttpContext.Current.Request.Browser) && !SearchCommon.IsChrome(HttpContext.Current.Request.Browser))
		{
			RenderLink(output);
			return;
		}
		output.Write("<table class=\"ms-unselectedtitle\" width=\"100%\" height=\"21\" ID=");
		RenderID(output, fEscape: false);
		HttpEncodingUtility.HtmlAttributeEncode("title", StringResourceManager.GetString(LocStringId.ECB_ItemMenu_Label).Replace("{0}", Text), output);
		if (m_fIsNarrow)
		{
			output.Write(" width=1%");
		}
		if (!UseWSSMenu)
		{
			output.Write(" style=\"margin-top:2;\" hidefocus=true onfocus=\"ecbFocus(event, '");
			RenderID(output, fEscape: true);
			output.Write("')\" onmouseover=\"ecbMouseOver(event, '");
			RenderID(output, fEscape: true);
			output.Write("')\" language=\"jscript\" OnClick=\"mnuOpen");
			RenderMenuParameters(output);
			output.Write("\" OnKeypress=\"mnuKeyPress");
			RenderMenuParameters(output);
			output.Write("\" TabIndex=");
		}
		else
		{
			output.Write(" style=\"margin-top:2;\" hidefocus=true onfocus=\"try{OnLink(this);}catch (e){}\" ");
			output.Write("onmouseover=\"OnItem(this)\" CTXName=\"ctx1\" ItemId=\"");
			output.Write(HttpEncodingUtility.HtmlAttributeEncode(ItemID));
			output.Write("\" language=\"jscript\" TabIndex=");
		}
		try
		{
			output.Write(TabIndex.ToString(CultureInfo.CurrentCulture));
		}
		catch (Exception)
		{
			output.Write("-1");
		}
		output.Write(" cellspacing=0 cellpadding=0><tr><td width=\"100%\" valign=\"top\" ");
		if (string.IsNullOrEmpty(CssClass))
		{
			HttpEncodingUtility.HtmlAttributeEncode("class", "ms-vb", output);
		}
		else
		{
			HttpEncodingUtility.HtmlAttributeEncode("class", CssClass, output);
		}
		if (m_fIsNarrow)
		{
			output.Write(" nowrap");
		}
		output.Write(">");
		RenderLink(output);
		output.Write("</td><td style=\"visibility:hidden;\"><img width=13 ");
		HttpEncodingUtility.HtmlUrlAttributeEncode("src", ResourceFilePath.SharedOrStsGlobalAdminImageUrl("downarrw.gif"), output);
		HttpEncodingUtility.HtmlAttributeEncode("alt", StringResourceManager.GetString(LocStringId.QuickLinks_EditECB_Text), output);
		output.Write("></td></tr></table>");
	}
}
