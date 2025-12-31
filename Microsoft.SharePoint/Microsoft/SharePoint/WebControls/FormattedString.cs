using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Renders a string formatted with .Net Composite Formatting. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[ParseChildren(false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class FormattedString : SPControl
{
	private string m_formatText;

	/// <summary>Gets or sets the composite formatted string with placeholders. </summary>
	/// <returns>A <see cref="T:System.String" /> containing a .Net composite formatted string. </returns>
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

	/// <summary>Gets or sets the encoding method that will be used to write the composite formatted string before the indexed placeholders are replaced with actual values. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.WebControls.SPEncodeMethod" /> value that specifies how the composite formatted string will be written in HTML. </returns>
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
		RenderFormattedString(output, ClientID, FormatText, EncodeMethod, Controls);
	}

	internal static void RenderFormattedString(HtmlTextWriter output, string ClientID, string FormatText, SPEncodeMethod EncodeMethod, ControlCollection Controls)
	{
		if (string.IsNullOrEmpty(FormatText))
		{
			return;
		}
		string[] array = new string[Controls.Count];
		int num = 0;
		StringBuilder stringBuilder = new StringBuilder();
		HtmlTextWriter htmlTextWriter = new HtmlTextWriter(new StringWriter(stringBuilder, CultureInfo.InvariantCulture));
		foreach (Control Control in Controls)
		{
			if (!(Control is LiteralControl))
			{
				stringBuilder.Length = 0;
				Control.RenderControl(htmlTextWriter);
				htmlTextWriter.Flush();
				array[num] = stringBuilder.ToString();
				num++;
			}
		}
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
		output.AddAttribute(HtmlTextWriterAttribute.Id, ClientID);
		output.RenderBeginTag(HtmlTextWriterTag.Span);
		string empty = string.Empty;
		try
		{
			empty = string.Format(CultureInfo.InvariantCulture, text, array);
		}
		catch (FormatException)
		{
			empty = string.Format(CultureInfo.InvariantCulture, SPUtility.EscapeForStringFormat(text), array);
		}
		output.Write(empty);
		output.RenderEndTag();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebControls.FormattedString" /> class. </summary>
	public FormattedString()
	{
	}
}
