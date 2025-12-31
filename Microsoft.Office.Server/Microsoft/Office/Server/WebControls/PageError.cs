using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Implements a control that renders error and warning messages.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PageError : Control
{
	/// <summary>Specifies the type of the page error image that is used in <see cref="T:Microsoft.Office.Server.WebControls.PageError" /> class to determine the image displayed.
	/// </summary>
	public enum PageErrorImage
	{
		/// <summary>Specifies enumeration value that indicates the error image.</summary>
		Error,
		/// <summary>Specifies the enumeration value that indicates the warning image.</summary>
		Warning
	}

	private string m_strEncodedErrorText = string.Empty;

	private string m_strErrorText = string.Empty;

	private PageErrorImage m_Image;

	/// <summary>Gets or sets the encoded error or warning text.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the HTML encoded error or warning text.</returns>
	public string EncodedErrorText
	{
		get
		{
			return m_strEncodedErrorText;
		}
		set
		{
			m_strEncodedErrorText = value;
			m_strErrorText = string.Empty;
		}
	}

	/// <summary>Gets or sets the error collection string.</summary>
	/// <returns>The <see cref="T:System.String" /> object that represents the error collection string. Setting this property also sets the encoded error text to include the new error text.</returns>
	public string ErrorText
	{
		get
		{
			return m_strErrorText;
		}
		set
		{
			if (value != null && value.Length > 0 && !m_strErrorText.Contains(value))
			{
				if (m_strErrorText == null)
				{
					m_strErrorText = string.Empty;
				}
				else if (m_strErrorText.Length > 0)
				{
					m_strErrorText += "<br><br>";
				}
				m_strErrorText += value;
				m_strEncodedErrorText = SPHttpUtility.HtmlEncodeAllowSimpleTextFormatting(m_strErrorText);
			}
		}
	}

	/// <summary>Gets or sets the value used to determine the image displayed by the control. </summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.WebControls.PageError.PageErrorImage" /> enumeration value that specifies which type of image to display.</returns>
	public PageErrorImage Image
	{
		get
		{
			return m_Image;
		}
		set
		{
			m_Image = value;
		}
	}

	/// <summary>Initializes the <see cref="P:Microsoft.Office.Server.WebControls.PageError.ErrorText" /> property.</summary>
	public new void Init()
	{
		m_strErrorText = string.Empty;
	}

	/// <summary>Renders the error or warning message with the correct image.</summary>
	/// <param name="output">The <see cref="T:System.Web.UI.HtmlTextWriter" /> object that receives the server control content. </param>
	protected override void Render(HtmlTextWriter output)
	{
		if (EncodedErrorText != null && EncodedErrorText.Length > 0)
		{
			output.Write("\n<!-- error description begins -->\n");
			output.Write("<div id=\"");
			output.Write(HttpEncodingUtility.HtmlAttributeEncode(ClientID));
			output.Write("\"><table border=0 cellpadding=0 class=ms-pgerr><tr><td>");
			output.Write("<img alt=\"");
			string urlAttributeToEncode = string.Empty;
			switch (Image)
			{
			case PageErrorImage.Error:
				output.Write(StringResourceManager.GetString("PageLevelErrorAltError") + "\"");
				urlAttributeToEncode = "/_Layouts/Images/crit_32.gif";
				break;
			case PageErrorImage.Warning:
				output.Write(StringResourceManager.GetString("PageLevelErrorAltWarning") + "\"");
				urlAttributeToEncode = "/_Layouts/Images/errlg.GIF";
				break;
			default:
				output.Write("\"");
				break;
			}
			HttpEncodingUtility.HtmlUrlAttributeEncode("src", urlAttributeToEncode, output);
			output.Write(" hspace=\"2\" /></td>");
			output.Write("<td class=\"ms-errorinl\">");
			output.Write(EncodedErrorText);
			output.Write("</td></tr></table></div>");
			output.Write("\n<!-- error description ends -->\n");
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.WebControls.PageError" /> class.</summary>
	public PageError()
	{
	}
}
