using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.DocumentManagement.WebControls;

/// <summary>Represents the custom base document control for the multiple language document libraries.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MultiLangBaseDocFieldControl : BaseFieldControl
{
	internal const string k_strBaseDocument = "TranslationBaseDocument";

	private const string k_strValueField = "ValueField";

	private const string k_strTextField = "TextField";

	private RadioButton m_radioButtonNo;

	private RadioButton m_radioButtonYes;

	private DropDownList m_dropdown1;

	private DataView m_dataSource;

	private DataTable m_dt;

	/// <summary>Gets the value of the <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangBaseDocFieldControl" /> object.</summary>
	/// <returns>An object representing the value of the <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangBaseDocFieldControl" /> object.</returns>
	public override object Value
	{
		get
		{
			EnsureChildControls();
			try
			{
				if (m_radioButtonNo.Checked || m_dropdown1.Items.Count == 0)
				{
					return ListItem.File.Name;
				}
				return m_dropdown1.SelectedValue;
			}
			catch (ArgumentNullException)
			{
				return null;
			}
		}
	}

	private DataView DataSource
	{
		get
		{
			if (m_dataSource == null)
			{
				m_dt = new DataTable();
				m_dt.Locale = CultureInfo.InvariantCulture;
				m_dt.Columns.Add(new DataColumn("ValueField", typeof(string)));
				m_dt.Columns.Add(new DataColumn("TextField", typeof(string)));
				SPQuery sPQuery = new SPQuery();
				sPQuery.Folder = ListItem.File.ParentFolder;
				sPQuery.RowLimit = 200u;
				sPQuery.Query = ContentIterator.ItemEnumerationOrderByPath;
				sPQuery.ViewFields = ContentIterator.ItemCoreViewFields + "<FieldRef Name='TranslationBaseDocument'/>";
				sPQuery.ViewFieldsOnly = true;
				ContentIterator contentIterator = new ContentIterator();
				contentIterator.ProcessListItems(base.List, sPQuery, MaybeAddItemToBaseDocumentTable, FRethrowOnMaybeAddError);
				m_dataSource = new DataView(m_dt);
				m_dataSource.Sort = "TextField";
			}
			return m_dataSource;
		}
	}

	private void MaybeAddItemToBaseDocumentTable(SPListItem item)
	{
		if (item.ID != base.ItemId && item.FileSystemObjectType != SPFileSystemObjectType.Folder)
		{
			string text = (string)item["TranslationBaseDocument"];
			string name = item.File.Name;
			if (string.IsNullOrEmpty(text) || text == name)
			{
				DataRow dataRow = m_dt.NewRow();
				object value = (dataRow[1] = name);
				dataRow[0] = value;
				m_dt.Rows.Add(dataRow);
			}
		}
	}

	private bool FRethrowOnMaybeAddError(SPListItem item, Exception e)
	{
		return false;
	}

	protected override void RenderFieldForInput(HtmlTextWriter output)
	{
		if (DataSource.Count != 0)
		{
			output.AddAttribute(HtmlTextWriterAttribute.Cellpadding, "0");
			output.AddAttribute(HtmlTextWriterAttribute.Cellspacing, "1");
			output.RenderBeginTag(HtmlTextWriterTag.Table);
			output.RenderBeginTag(HtmlTextWriterTag.Tr);
			output.AddAttribute(HtmlTextWriterAttribute.Nowrap, "true");
			output.AddAttribute(HtmlTextWriterAttribute.Valign, "top");
			output.AddAttribute(HtmlTextWriterAttribute.Class, "ms-formdescription");
			output.AddAttribute(HtmlTextWriterAttribute.Colspan, "2");
			output.RenderBeginTag(HtmlTextWriterTag.Td);
			output.Write(SPHttpUtility.HtmlEncode(Utility.GetResourceString(PolicyResourceManager.Ids.MultiLang_BaseDocControlDesc)));
			output.RenderEndTag();
			output.RenderEndTag();
			output.RenderBeginTag(HtmlTextWriterTag.Tr);
			output.AddAttribute(HtmlTextWriterAttribute.Nowrap, "true");
			output.AddAttribute(HtmlTextWriterAttribute.Colspan, "2");
			output.RenderBeginTag(HtmlTextWriterTag.Td);
			m_radioButtonNo.RenderControl(output);
			output.RenderEndTag();
			output.RenderEndTag();
			output.RenderBeginTag(HtmlTextWriterTag.Tr);
			output.AddAttribute(HtmlTextWriterAttribute.Nowrap, "true");
			output.RenderBeginTag(HtmlTextWriterTag.Td);
			m_radioButtonYes.RenderControl(output);
			output.RenderEndTag();
			output.AddAttribute(HtmlTextWriterAttribute.Width, "100%");
			output.RenderBeginTag(HtmlTextWriterTag.Td);
			output.Write("&nbsp;");
			output.AddAttribute(HtmlTextWriterAttribute.Onclick, string.Format(CultureInfo.InvariantCulture, "SetChoiceOption('{0}')", new object[1] { SPHttpUtility.EcmaScriptStringLiteralEncode(m_radioButtonYes.ClientID) }), fEncode: false);
			m_dropdown1.RenderControl(output);
			output.RenderEndTag();
			output.RenderEndTag();
			output.RenderEndTag();
		}
	}

	protected override void CreateChildControls()
	{
		base.CreateChildControls();
		if (base.ControlMode == SPControlMode.Display)
		{
			return;
		}
		m_radioButtonNo = new RadioButton();
		m_radioButtonNo.Text = SPHttpUtility.HtmlEncode(Utility.GetResourceString(PolicyResourceManager.Ids.MultiLang_No));
		m_radioButtonNo.ID = "idRadioButtonNo";
		m_radioButtonNo.TabIndex = 1;
		m_radioButtonNo.CssClass = "ms-RadioText";
		m_radioButtonNo.GroupName = "RadioGroup1";
		m_radioButtonNo.Checked = true;
		Controls.Add(m_radioButtonNo);
		m_radioButtonYes = new RadioButton();
		m_radioButtonYes.Text = SPHttpUtility.HtmlEncode(Utility.GetResourceString(PolicyResourceManager.Ids.MultiLang_Yes));
		m_radioButtonYes.ID = "idRadioButtonYes";
		m_radioButtonYes.TabIndex = 1;
		m_radioButtonYes.CssClass = "ms-RadioText";
		m_radioButtonYes.GroupName = "RadioGroup1";
		Controls.Add(m_radioButtonYes);
		m_dropdown1 = new DropDownList();
		m_dropdown1.ID = "idDropDownList";
		m_dropdown1.TabIndex = 1;
		m_dropdown1.CssClass = "ms-RadioText";
		m_dropdown1.ToolTip = Field.Title;
		m_dropdown1.DataSource = DataSource;
		m_dropdown1.DataValueField = "ValueField";
		m_dropdown1.DataTextField = "TextField";
		m_dropdown1.DataBind();
		Controls.Add(m_dropdown1);
		if (Page.IsPostBack || base.ControlMode != SPControlMode.Edit)
		{
			return;
		}
		int i;
		for (i = 0; i < m_dropdown1.Items.Count; i++)
		{
			string text = (string)ListItem["TranslationBaseDocument"];
			if (!string.IsNullOrEmpty(text) && text == m_dropdown1.Items[i].Value)
			{
				m_dropdown1.SelectedIndex = i;
				break;
			}
		}
		m_radioButtonYes.Checked = i < m_dropdown1.Items.Count;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.DocumentManagement.WebControls.MultiLangBaseDocFieldControl" /> object.</summary>
	public MultiLangBaseDocFieldControl()
	{
	}
}
