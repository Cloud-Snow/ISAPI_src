using System;
using System.Globalization;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.SocialData;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.WebControls;

internal sealed class ThoughtItemListTemplate : ITemplate
{
	private const int C_DISPLAY_LENGTH = 25;

	private ListItemType templateType;

	private EventHandler _delEventHdler;

	private EventHandler _privEventHdler;

	private bool _isFilteredByTag;

	internal bool IsFilteredByTag
	{
		get
		{
			return _isFilteredByTag;
		}
		set
		{
			_isFilteredByTag = value;
		}
	}

	internal event EventHandler DeleteEventHandler
	{
		add
		{
			_delEventHdler = (EventHandler)Delegate.Combine(_delEventHdler, value);
		}
		remove
		{
			_delEventHdler = (EventHandler)Delegate.Remove(_delEventHdler, value);
		}
	}

	internal event EventHandler VisbleScopeChangeEventHandler
	{
		add
		{
			_privEventHdler = (EventHandler)Delegate.Combine(_privEventHdler, value);
		}
		remove
		{
			_privEventHdler = (EventHandler)Delegate.Remove(_privEventHdler, value);
		}
	}

	public ThoughtItemListTemplate(ListItemType type)
	{
		templateType = type;
	}

	public void InstantiateIn(Control repItem)
	{
		PlaceHolder placeHolder = new PlaceHolder();
		switch (templateType)
		{
		case ListItemType.Header:
			placeHolder.Controls.Add(new LiteralControl("<div>"));
			break;
		case ListItemType.Item:
		{
			placeHolder.Controls.Add(new LiteralControl("<div class=\"itembox\">"));
			LiteralControl literalControl = new LiteralControl();
			literalControl.ID = "icon";
			placeHolder.Controls.Add(literalControl);
			placeHolder.Controls.Add(new LiteralControl("&nbsp;"));
			LiteralControl literalControl2 = new LiteralControl();
			literalControl2.ID = "itemHeader";
			placeHolder.Controls.Add(literalControl2);
			placeHolder.Controls.Add(new LiteralControl("<br/>"));
			placeHolder.Controls.Add(new LiteralControl("<div class=\"commentbox\">"));
			Label label = new Label();
			label.ID = "note";
			placeHolder.Controls.Add(label);
			placeHolder.Controls.Add(new LiteralControl("</div>"));
			HyperLink hyperLink = new HyperLink();
			hyperLink.CssClass = "viewactivities";
			hyperLink.ID = "lnkFTN";
			hyperLink.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Thought_Activities_Link));
			hyperLink.ToolTip = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Thought_ToolTip_ViewActivities));
			placeHolder.Controls.Add(hyperLink);
			if (_privEventHdler != null)
			{
				CheckBox checkBox = new CheckBox();
				checkBox.CssClass = "private";
				checkBox.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Thought_Item_MakePrivate));
				checkBox.ToolTip = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Thought_ToolTip_MakePrivate));
				checkBox.AutoPostBack = true;
				checkBox.CheckedChanged += _privEventHdler;
				checkBox.ID = "chkPrivate";
				placeHolder.Controls.Add(checkBox);
			}
			if (_delEventHdler != null)
			{
				LinkButton linkButton = new LinkButton();
				linkButton.CssClass = "delete";
				linkButton.ID = "lnkDel";
				linkButton.Text = SPHttpUtility.HtmlEncode(StringResourceManager.GetString(LocStringId.Thought_Item_Delete));
				linkButton.Click += _delEventHdler;
				linkButton.OnClientClick = "return confirm('" + SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.SitesIAdded_Delete_Confirm_Text)) + "');";
				placeHolder.Controls.Add(linkButton);
			}
			placeHolder.Controls.Add(new LiteralControl("</div>"));
			placeHolder.DataBinding += Item_DataBinding;
			break;
		}
		case ListItemType.Footer:
			placeHolder.Controls.Add(new LiteralControl("</div>"));
			break;
		}
		repItem.Controls.Add(placeHolder);
	}

	private void Item_DataBinding(object sender, EventArgs e)
	{
		PlaceHolder placeHolder = (PlaceHolder)sender;
		RepeaterItem repeaterItem = (RepeaterItem)placeHolder.NamingContainer;
		SocialItemKind socialItemKind = (SocialItemKind)DataBinder.Eval(repeaterItem.DataItem, "Kind");
		string text = (string)DataBinder.Eval(repeaterItem.DataItem, "Title");
		string text2 = (string)DataBinder.Eval(repeaterItem.DataItem, "URL");
		DateTime date = (DateTime)DataBinder.Eval(repeaterItem.DataItem, "LastModified");
		string text3 = (string)DataBinder.Eval(repeaterItem.DataItem, "Note");
		string text4 = (string)DataBinder.Eval(repeaterItem.DataItem, "Tag");
		string valueToEncode = (string)DataBinder.Eval(repeaterItem.DataItem, "TagID");
		LiteralControl literalControl = (LiteralControl)placeHolder.FindControl("itemHeader");
		LiteralControl literalControl2 = (LiteralControl)placeHolder.FindControl("icon");
		string valueToEncode2 = "";
		string valueToEncode3 = "";
		switch (socialItemKind)
		{
		case SocialItemKind.Tag:
		{
			if (SocialUIHelper.GetImageFromTermLabel(text4) != null)
			{
				string text7 = HttpEncodingUtility.HtmlAttributeEncode(SPHttpUtility.NoEncode(StringResourceManager.GetString(LocStringId.Thought_ToolTip_ItemTagged)));
				valueToEncode3 = "<img alt='{0}' title='{0}' src=\"" + SPHttpUtility.HtmlUrlAttributeEncode(SPHttpUtility.NoEncode("/_layouts/images/" + SocialUIHelper.GetImageFromTermLabel(text4))) + "\" align=\"middle\" width=\"16px\" height=\"16px\"/>";
				valueToEncode3 = string.Format(CultureInfo.InvariantCulture, valueToEncode3, new object[1] { text7 });
			}
			valueToEncode2 = StringResourceManager.GetString(LocStringId.Thought_ItemHeader_Tag);
			string urlAttributeToEncode = SocialDataGlobal.GetTagProfileUrl(SPServiceContext.Current).AbsoluteUri + "?" + SPHttpUtility.UrlKeyValueEncode("TermID", valueToEncode);
			string text8 = string.Format(CultureInfo.CurrentCulture, SPHttpUtility.NoEncode("<a href=\"{0}\" title=\"{1}\">{2}</a>"), new object[3]
			{
				SPHttpUtility.HtmlUrlAttributeEncode(text2),
				SPHttpUtility.HtmlEncode(text),
				SPHttpUtility.HtmlEncode(CutStr(text))
			});
			string valueToEncode4 = "<a href=\"{0}\" title=\"{1}\">{2}</a>";
			string text9 = string.Format(CultureInfo.CurrentCulture, SPHttpUtility.NoEncode(valueToEncode4), new object[3]
			{
				SPHttpUtility.HtmlUrlAttributeEncode(urlAttributeToEncode),
				SPHttpUtility.HtmlEncode(text4),
				SPHttpUtility.HtmlEncode(CutStr(text4))
			});
			valueToEncode2 = string.Format(CultureInfo.CurrentCulture, valueToEncode2, new object[3]
			{
				text8,
				text9,
				SPHttpUtility.HtmlEncode(SPUtility.FormatDate(SPContext.Current.Web, date, SPDateFormat.DateOnly))
			});
			break;
		}
		case SocialItemKind.Note:
		{
			string text5 = HttpEncodingUtility.HtmlAttributeEncode(SPHttpUtility.NoEncode(StringResourceManager.GetString(LocStringId.Thought_ToolTip_ItemNote)));
			valueToEncode3 = string.Format(CultureInfo.InvariantCulture, "<img alt='{0}' title='{0}' src=\"/_layouts/images/noteboard_16x16.png\"  align=\"middle\" width=\"16\" height=\"16\"/>", new object[1] { text5 });
			valueToEncode2 = StringResourceManager.GetString(LocStringId.Thought_ItemHeader_Note);
			string text6 = string.Format(CultureInfo.CurrentCulture, SPHttpUtility.NoEncode("<a href=\"{0}\" title=\"{1}\">{2}</a>"), new object[3]
			{
				SPHttpUtility.HtmlUrlAttributeEncode(text2),
				SPHttpUtility.HtmlEncode(text),
				SPHttpUtility.HtmlEncode(CutStr(text))
			});
			valueToEncode2 = string.Format(CultureInfo.CurrentCulture, valueToEncode2, new object[2]
			{
				text6,
				SPHttpUtility.HtmlEncode(SPUtility.FormatDate(SPContext.Current.Web, date, SPDateFormat.DateOnly))
			});
			if (!string.IsNullOrEmpty(text3))
			{
				Label label = (Label)placeHolder.FindControl("note");
				label.Text = SPHttpUtility.NoEncode(text3) + "<br/>";
			}
			break;
		}
		}
		literalControl.Text = SPHttpUtility.NoEncode(valueToEncode2);
		literalControl2.Text = SPHttpUtility.NoEncode(valueToEncode3);
		CheckBox checkBox = (CheckBox)placeHolder.FindControl("chkPrivate");
		if (checkBox != null)
		{
			if (socialItemKind != SocialItemKind.Note)
			{
				bool flag = (bool)DataBinder.Eval(repeaterItem.DataItem, "IsPrivate");
				checkBox.Visible = true;
				if (flag)
				{
					checkBox.Checked = true;
				}
				else
				{
					checkBox.Checked = false;
				}
			}
			else
			{
				checkBox.Visible = false;
			}
		}
		HyperLink hyperLink = (HyperLink)placeHolder.FindControl("lnkFTN");
		string text10 = ((socialItemKind == SocialItemKind.Tag) ? "0" : "1");
		string text11 = SPHttpUtility.EcmaScriptStringLiteralEncode(text2);
		string text12 = SPHttpUtility.EcmaScriptStringLiteralEncode(text);
		string function = "function(){OpenTRC('" + text11 + "', '" + text12 + "', " + text10 + ");}";
		string scriptFile = "SocialData.js";
		string type = "OpenTRC";
		string text13 = SocialScriptSafeFunctionRunnerRegister.BuildClientFunctionScript(function, scriptFile, type);
		hyperLink.NavigateUrl = "javascript:" + text13;
	}

	private static string CutStr(string str)
	{
		if (str.Length < 25)
		{
			return str;
		}
		return str.Substring(0, 25) + "...";
	}
}
