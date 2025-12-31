using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SiteDocumentsAddControl : PlaceHolder
{
	private class AddFormRadioButton : RadioButton
	{
		private string m_Value;

		private string m_ClientOnClick;

		public string Value
		{
			get
			{
				return m_Value;
			}
			set
			{
				m_Value = value;
			}
		}

		public string ClientOnClick
		{
			get
			{
				return m_ClientOnClick;
			}
			set
			{
				m_ClientOnClick = value;
			}
		}

		internal string NameOnForm => NamingContainer.UniqueID + "$" + GroupName;

		protected override void Render(HtmlTextWriter writer)
		{
			writer.Write("<table><tr><td><input type=\"radio\" ");
			if (Checked)
			{
				writer.Write("checked=\"checked\" ");
			}
			if (!Enabled)
			{
				writer.Write("disabled ");
			}
			HttpEncodingUtility.HtmlAttributeEncode("id", ClientID, writer);
			HttpEncodingUtility.HtmlAttributeEncode("name", NameOnForm, writer);
			HttpEncodingUtility.HtmlAttributeEncode("value", Value, writer);
			HttpEncodingUtility.HtmlAttributeEncode("AccessKey", AccessKey, writer);
			HttpEncodingUtility.HtmlAttributeEncode("onClick", ClientOnClick, writer);
			writer.Write("/></td><td class=\"ms-authoringcontrols\"><label ");
			HttpEncodingUtility.HtmlAttributeEncode("for", ClientID, writer);
			writer.Write(">");
			SPHttpUtility.HtmlEncode(Text, writer);
			writer.Write("</label></td></tr></table>");
		}
	}

	private const int k_IndentIncrement = 10;

	private SiteDocuments m_siteDocuments;

	private SiteDocumentSelector m_selector;

	internal SiteDocumentSelector Selector
	{
		get
		{
			return m_selector;
		}
		set
		{
			m_selector = value;
		}
	}

	public SiteDocumentsAddControl(SiteDocuments siteDocuments)
	{
		m_siteDocuments = siteDocuments;
	}

	private void WrapControlInRow(Control ctrl, int nIndent)
	{
		if (nIndent > 0)
		{
			Controls.Add(new LiteralControl("<tr><td width='100%' style=\"PADDING-LEFT: " + nIndent.ToString(CultureInfo.InvariantCulture) + "px\">"));
		}
		else
		{
			Controls.Add(new LiteralControl("<tr><td width='100%'>"));
		}
		Controls.Add(ctrl);
		Controls.Add(new LiteralControl("</td></tr>"));
	}

	internal void PrepareToRender(List<SerializableTab> harvestedTabs)
	{
		Controls.Add(new LiteralControl("<tr><td width='100%' class=ms-authoringcontrols><b>" + SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_Banner_Text)) + "</b></td></tr>"));
		Controls.Add(new LiteralControl("<tr><td width='100%' class=ms-authoringcontrols><table width='100%'>"));
		int num = 0;
		string dropdownNameOnForm = string.Empty;
		AddFormRadioButton btnSelect = null;
		if (m_siteDocuments.ShowMemberships)
		{
			num = PrepareToRenderRadios(harvestedTabs, out btnSelect, out dropdownNameOnForm);
		}
		LabelLoc labelLoc = new LabelLoc();
		labelLoc.CssClass = "ms-authoringcontrols";
		labelLoc.TextLocId = LocStringId.MyDocuments_CreateTab_URL_Label;
		WrapControlInRow(labelLoc, num);
		TextBox textBox = new TextBoxLoc();
		textBox.Style.Add(HtmlTextWriterStyle.Width, "100%");
		textBox.Text = "http://";
		textBox.AccessKey = StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_URL_AccessKey);
		textBox.Attributes.Add("dir", "ltr");
		textBox.ToolTip = StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_URL_Label);
		checked
		{
			WrapControlInRow(textBox, num + 10);
			Label label = CreateHiddenError(StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_URLError_Label));
			WrapControlInRow(label, num + 10);
			TextBox textBox2 = new TextBox();
			textBox2.Attributes.Add("style", "display:none");
			textBox2.Text = "invalid";
			WrapControlInRow(textBox2, 0);
			labelLoc = new LabelLoc();
			labelLoc.CssClass = "ms-authoringcontrols";
			labelLoc.TextLocId = LocStringId.MyDocuments_CreateTab_SiteName_Label;
			WrapControlInRow(labelLoc, num);
			TextBox textBox3 = new TextBox();
			textBox3.Style.Add(HtmlTextWriterStyle.Width, "100%");
			textBox3.AccessKey = StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_SiteName_AccessKey);
			textBox3.ToolTip = StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_SiteName_Label);
			WrapControlInRow(textBox3, num + 10);
			Label label2 = CreateHiddenError(StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_EmptyNameError_Label));
			WrapControlInRow(label2, num + 10);
			textBox3.Attributes.Add("onKeyPress", "document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(label2.ClientID) + "').style.display = 'none';");
			Controls.Add(new LiteralControl("<tr><td><div>"));
			ButtonLoc buttonLoc = new ButtonLoc();
			buttonLoc.CssClass = "ms-ButtonHeightWidth";
			buttonLoc.Text = StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_Button_Text);
			Controls.Add(buttonLoc);
			if (Selector.TabCount > 0)
			{
				ButtonLoc buttonLoc2 = new ButtonLoc();
				buttonLoc2.CssClass = "ms-ButtonHeightWidth";
				buttonLoc2.Text = StringResourceManager.GetString(LocStringId.Page_CancelButton_Text);
				buttonLoc2.OnClientClick = "ClearAllData();" + Selector.GetScriptToDisplayFirstTab;
				Controls.Add(buttonLoc2);
			}
			Controls.Add(new LiteralControl("</div></td></tr>"));
			Controls.Add(new LiteralControl("</table></td></tr>"));
			WireUpJS(dropdownNameOnForm, buttonLoc, btnSelect, textBox, label, textBox2, textBox3, label2);
		}
	}

	private static Label CreateHiddenError(string strErrorMessage)
	{
		Label label = new Label();
		label.CssClass = "ms-error";
		label.Attributes.Add("style", "display:none");
		label.Text = SPHttpUtility.HtmlEncode(strErrorMessage);
		return label;
	}

	private int PrepareToRenderRadios(List<SerializableTab> harvestedTabs, out AddFormRadioButton btnSelect, out string dropdownNameOnForm)
	{
		Controls.Add(new LiteralControl("<tr><td class=ms-authoringcontrols>"));
		btnSelect = new AddFormRadioButton();
		btnSelect.Value = "Select";
		btnSelect.Text = StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_SelectSite_RadioButton);
		btnSelect.GroupName = "CreateGroup";
		Controls.Add(btnSelect);
		AddFormRadioButton addFormRadioButton = new AddFormRadioButton();
		Controls.Add(new LiteralControl("</td></tr>"));
		DropDownList dropDownList = new DropDownList();
		dropDownList.Style.Add(HtmlTextWriterStyle.Width, "100%");
		dropDownList.AccessKey = StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_SelectSite_DropDown_AccessKey);
		dropDownList.ToolTip = StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_SelectSite_RadioButton);
		WrapControlInRow(dropDownList, 40);
		dropDownList.Items.Clear();
		dropDownList.Enabled = true;
		btnSelect.Enabled = true;
		btnSelect.Checked = true;
		if (harvestedTabs != null && harvestedTabs.Count > 0)
		{
			foreach (SerializableTab harvestedTab in harvestedTabs)
			{
				SerializableTab serializableTab = new SerializableTab(harvestedTab);
				serializableTab.TabType = TabType.UserChoice;
				ListItem listItem = new ListItem(serializableTab.Pair.Text, SerializableTab.SerializeTab(serializableTab));
				listItem.Attributes.Add("title", serializableTab.Pair.uri.AbsoluteUri);
				dropDownList.Items.Add(listItem);
			}
		}
		else
		{
			dropDownList.Enabled = false;
			btnSelect.Enabled = false;
			addFormRadioButton.Checked = true;
		}
		addFormRadioButton.Text = StringResourceManager.GetString(LocStringId.MyDocuments_CreateTab_URL_Description_RadioButton);
		addFormRadioButton.CssClass = "ms-vb";
		addFormRadioButton.GroupName = "CreateGroup";
		WrapControlInRow(addFormRadioButton, 0);
		dropdownNameOnForm = dropDownList.UniqueID;
		return 30;
	}

	private void WireUpJS(string dropdownNameOnForm, Button btnSubmit, AddFormRadioButton radioSelect, TextBox txtUrl, Label labUrlError, TextBox txtUrlValidated, TextBox txtDesc, Label labEmptySiteNameError)
	{
		string text = "new Array (document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtDesc.ClientID) + "'), document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(labUrlError.ClientID) + "'), document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtUrlValidated.ClientID) + "'), document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(labEmptySiteNameError.ClientID) + "'))";
		string callbackEventReference = Page.ClientScript.GetCallbackEventReference(m_siteDocuments, "this.value", "SiteDocumentsGetSiteNameCallBackSuccess", text, "SiteDocumentsGetSiteNameCallBackFailure", useAsync: false);
		txtUrl.Attributes.Add("onKeyDown", "document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(labUrlError.ClientID) + "').style.display = 'none'; return CreateOnEnter(event);");
		txtUrl.Attributes.Add("onBlur", "SiteDocumentsPreCallBack (" + text + "); if (this.value == 'http://') {document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtUrlValidated.ClientID) + "').value = 'invalid';} else {" + callbackEventReference + ";}");
		txtDesc.Attributes.Add("onKeyDown", "return CreateOnEnter(event);");
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, "SiteDocumentsGetSiteNameCallBack"))
		{
			string script = "\r\n                function ClearAllData()\r\n                {\r\n                    var titleTxtBox = document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtDesc.ClientID) + "');\r\n                    var urlTxtBox = document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtUrl.ClientID) + "');\r\n                    titleTxtBox.value = '';\r\n                    urlTxtBox.value = 'http://';\r\n                }\r\n                function SiteDocumentsSetUrlFieldValid (ctrlValidated)\r\n                {\r\n                    ctrlValidated.value = 'valid';\r\n                }\r\n                function SiteDocumentsPreCallBack(clientContext)\r\n                {\r\n                    clientContext[2].value = '';\r\n                }\r\n                function SiteDocumentsGetSiteNameCallBackSuccess(result, clientContext)\r\n                {\r\n                    if (clientContext[0].value == '')\r\n                        clientContext[0].value = result;\r\n                    clientContext[1].style.display = 'none';\r\n                    SiteDocumentsSetUrlFieldValid (clientContext[2]);\r\n                    if (clientContext[0].value != '')\r\n                    {\r\n                        clientContext[3].style.display = 'none';\r\n                    }\r\n                }\r\n                function SiteDocumentsGetSiteNameCallBackFailure(result, clientContext)\r\n                {\r\n                    clientContext[1].style.display = '';\r\n                    clientContext[2].value = 'invalid';\r\n                }\r\n                ";
			SPPageContentManager.RegisterClientScriptBlock(Page, Page.GetType(), "SiteDocumentsGetSiteNameCallBack", script);
		}
		SerializableTab serializableTab = new SerializableTab();
		serializableTab.TabType = TabType.CreateForm;
		serializableTab.Pair = new TextUriPair(((radioSelect == null) ? string.Empty : radioSelect.NameOnForm) + ":" + dropdownNameOnForm + ":" + txtDesc.UniqueID + ":" + txtUrl.UniqueID, null);
		string text2 = "SiteDocumentsSubmitCreateTab" + ClientID;
		btnSubmit.OnClientClick = string.Format(CultureInfo.InvariantCulture, "{0} (); return false;", new object[1] { text2 });
		string script2 = "\r\nfunction " + text2 + "()\r\n{\r\n  ctrlSubmit = document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(btnSubmit.ClientID) + "');\r\n  " + ((radioSelect == null) ? "ctrlRadio = null;" : ("ctrlRadio = document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(radioSelect.ClientID) + "');")) + "\r\n  var error = false;\r\n  ctrlSubmit.disabled = 'disabled';\r\n  if (!ctrlRadio || !ctrlRadio.checked)\r\n  {\r\n    if (document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtUrlValidated.ClientID) + "').value == '')\r\n    {\r\n      setTimeout ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(text2 + "()") + "', 100);\r\n      return;\r\n    }\r\n    if (document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtUrlValidated.ClientID) + "').value != 'valid')\r\n    {\r\n      document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(labUrlError.ClientID) + "').style.display='';\r\n      error = true;\r\n    } \r\n    if (document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(txtDesc.ClientID) + "').value == '')\r\n    {\r\n      document.getElementById ('" + SPHttpUtility.EcmaScriptStringLiteralEncode(labEmptySiteNameError.ClientID) + "').style.display='';\r\n      error = true;\r\n    }\r\n  }\r\n  if (!error)\r\n  {\r\n      " + Page.ClientScript.GetPostBackEventReference(m_siteDocuments, SerializableTab.SerializeTab(serializableTab)) + ";\r\n      return;\r\n  }\r\n  ctrlSubmit.disabled = '';\r\n}\r\n\r\nfunction CreateOnEnter(e)\r\n{\r\n   if (!e) e = window.event;                   \r\n   if (e && e.keyCode == 13)\r\n   {\r\n      e.returnValue=false;\r\n      e.cancel = true;\r\n      " + text2 + "();\r\n      return false;\r\n   }\r\n   return true;\r\n}\r\n";
		SPPageContentManager.RegisterClientScriptBlock(Page, Page.GetType(), text2, script2);
		if (radioSelect != null)
		{
			string text3 = "SiteDocumentsCreateTabRadios" + Guid.NewGuid().ToString("N");
			RegisterRadioScript(text3);
			Controls.Add(new LiteralControl("<script>setTimeout('" + text3 + "()', 100);</script>"));
		}
	}

	private void RegisterRadioScript(string strRadioScriptName)
	{
		StringBuilder stringBuilder = new StringBuilder(100);
		stringBuilder.Append("function " + strRadioScriptName + " ()\n\r{\n\r");
		AddFormRadioButton addFormRadioButton = null;
		foreach (Control control in Controls)
		{
			if (control is AddFormRadioButton addFormRadioButton2)
			{
				addFormRadioButton = addFormRadioButton2;
				addFormRadioButton.ClientOnClick = strRadioScriptName + "();";
			}
			else if (addFormRadioButton != null && (control is DropDownList || control is TextBox))
			{
				stringBuilder.Append("if (document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(addFormRadioButton.ClientID) + "').checked){ document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(control.ClientID) + "').disabled = '';}else{ document.getElementById('" + SPHttpUtility.EcmaScriptStringLiteralEncode(control.ClientID) + "').disabled = 'disabled';}\n\r");
			}
		}
		stringBuilder.Append("}\n\r");
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(SiteDocumentsAddControl), strRadioScriptName, stringBuilder.ToString());
	}

	protected override void Render(HtmlTextWriter writer)
	{
		writer.Write("<table width='100%' style=\"display:none\" ");
		HttpEncodingUtility.HtmlAttributeEncode("id", ClientID, writer);
		writer.Write(">");
		base.Render(writer);
		writer.Write("</table>");
	}
}
