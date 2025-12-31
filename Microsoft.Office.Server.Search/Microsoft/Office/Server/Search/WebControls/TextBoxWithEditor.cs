using System;
using System.Drawing;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.WebControls;

/// <summary>Displays a text box control for user input (for example,  XML markup.).</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
public class TextBoxWithEditor : TextBox
{
	private Label editorLabel;

	private Label star;

	private Button editorButton;

	private string isRequired;

	/// <summary>Gets or sets a value that labels the text box in the user interface.</summary>
	public string LabelText
	{
		get
		{
			return editorLabel.Text;
		}
		set
		{
			editorLabel.Text = value;
		}
	}

	/// <summary>Gets or sets a value that determines whether the text box is required.</summary>
	public string IsRequired
	{
		get
		{
			return isRequired;
		}
		set
		{
			isRequired = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.WebControls.TextBoxWithEditor" /> class.</summary>
	public TextBoxWithEditor()
	{
		editorLabel = new Label();
		editorButton = new Button();
		star = new Label();
	}

	/// <summary>Registers client script for generating postback events prior to rendering on the client.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		string value = ClientID + "_ShowEditor()";
		editorButton.UseSubmitBehavior = false;
		editorButton.Text = "...";
		editorButton.ToolTip = LabelText;
		editorButton.Attributes.Add("class", "ms-PropGridBuilderButton");
		editorButton.Attributes.Add("onclick", value);
		editorButton.Attributes.Add("style", "display:inline");
		editorLabel.Attributes.Add("class", "ms-authoringcontrols");
		star.Text = " *";
		star.ForeColor = Color.Red;
		star.Attributes.Add("class", "ms-authoringcontrols");
		string key = ClientID + "_Scripts";
		if (!Page.ClientScript.IsClientScriptBlockRegistered(key))
		{
			string script = "\r\nfunction " + ClientID + "_ShowEditor()\r\n{\r\n    var textBox = document.getElementById('" + ClientID + "');\r\n\r\n    if (textBox != null && textBox.disabled == false)\r\n    {\r\n        commonShowModalDialog('" + SPHttpUtility.EcmaScriptStringLiteralEncode(SPContext.Current.Web.Url + "/_layouts/zoombldr.aspx") + "',''," + ClientID + "_HandleCallBack,textBox);\r\n    }\r\n}\r\n\r\nfunction " + ClientID + "_HandleCallBack(text)\r\n{\r\n    var textBox = document.getElementById('" + ClientID + "');\r\n    if (textBox != null)\r\n    {\r\n        var maxLength = " + MaxLength + ";\r\n        if (text.length > maxLength)\r\n        {\r\n            text = text.substring(0,maxLength);\r\n        }\r\n        textBox.value = text;\r\n    }\r\n}\r\n";
			Page.ClientScript.RegisterClientScriptBlock(GetType(), key, script, addScriptTags: true);
		}
		Page.ClientScript.RegisterHiddenField("__spPickerHasReturnValue", "");
		Page.ClientScript.RegisterHiddenField("__spPickerReturnValueHolder", "");
	}

	/// <summary>Renders the <see cref="T:Microsoft.Office.Server.Search.WebControls.TextBoxWithEditor" /> control to the specified <see cref="T:System.Web.UI.HtmlTextWriter" /> object.</summary>
	/// <param name="writer"></param>
	protected override void Render(HtmlTextWriter writer)
	{
		writer.Write("<TABLE cellspacing='1' cellpadding='0' border='0'>");
		writer.Write("<TR>");
		writer.Write("<TD>");
		writer.Write("<label for=\"" + HttpEncodingUtility.HtmlAttributeEncode(ClientID) + "\">");
		editorLabel.RenderControl(writer);
		if (isRequired.Equals("true", StringComparison.OrdinalIgnoreCase))
		{
			star.RenderControl(writer);
		}
		writer.Write("</label>");
		writer.Write("</TD>");
		writer.Write("<TD>");
		writer.Write("</TD>");
		writer.Write("</TR>");
		writer.Write("<TR>");
		writer.Write("<TD>");
		CssClass = "ms-long";
		base.Render(writer);
		writer.Write("</TD>");
		writer.Write("<TD align='center' valign='top' width='40'>");
		editorButton.RenderControl(writer);
		writer.Write("</TD>");
		writer.Write("</TR>");
		writer.Write("</TABLE>");
	}
}
