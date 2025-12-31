using System;
using System.Collections.Generic;
using System.Text;
using System.Web.UI;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class UserControlledSiteDocumentsSelector : SiteDocumentSelector
{
	private Dictionary<Uri, object> m_dictAlreadyTracked = new Dictionary<Uri, object>();

	internal UserControlledSiteDocumentsSelector(SiteDocumentsAddControl adder, Control mysiteViewer, Control frame, SiteDocuments siteDocsContainer, IPersonalPage objPage)
		: base(adder, mysiteViewer, frame, siteDocsContainer, objPage)
	{
	}

	protected override void GenerateClientScriptToRenderTab(string toolbarID)
	{
		StringBuilder stringBuilder = new StringBuilder(2048);
		stringBuilder.Append("var " + base.ClientTabListName + " = new SiteDocumentTabList();");
		if (m_siteDocsContainer.ShowMemberships && m_objPersonalPage.PersonalWeb != null)
		{
			stringBuilder.Append(base.ClientTabListName + ".add('");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(TabType.NonEditable.ToString()));
			stringBuilder.Append("','");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(StringResourceManager.GetString(LocStringId.MultPages_MySite_Label)));
			stringBuilder.Append("','");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(GetNavigateUrl(new Uri(m_objPersonalPage.PersonalSiteUrl))));
			stringBuilder.Append("','");
			stringBuilder.Append(string.Empty);
			stringBuilder.AppendLine("');");
		}
		foreach (SerializableTab item in m_lstUserChoice)
		{
			if (!m_dictAlreadyTracked.ContainsKey(item.Pair.uri))
			{
				m_dictAlreadyTracked.Add(item.Pair.uri, null);
			}
			item.TabType = TabType.Delete;
			string scriptLiteralToEncode = null;
			if (m_siteDocsContainer.HasPermissionToEdit)
			{
				scriptLiteralToEncode = Page.ClientScript.GetPostBackEventReference(m_siteDocsContainer, SerializableTab.SerializeTab(item));
			}
			stringBuilder.Append(base.ClientTabListName + ".add('");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(item.TabType.ToString()));
			stringBuilder.Append("','");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(item.Pair.Text));
			stringBuilder.Append("','");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(GetNavigateUrl(item.Pair.uri)));
			stringBuilder.Append("','");
			stringBuilder.Append(SPHttpUtility.EcmaScriptStringLiteralEncode(scriptLiteralToEncode));
			stringBuilder.AppendLine("');");
		}
		stringBuilder.AppendLine(base.ClientTabListName + ".setTabListVarName(\"" + base.ClientTabListName + "\");");
		SPPageContentManager.RegisterClientScriptBlock(Page, typeof(SiteDocumentSelector), "TabDisplayScript" + ClientID, stringBuilder.ToString());
		string text = ((m_siteDocsContainer.UserControlledNavigation && m_siteDocsContainer.HasPermissionToEdit) ? "true" : "false");
		string text2 = StringResourceManager.GetString(LocStringId.ListTabStrip_AddNewTab_Text);
		string script = base.ClientTabListName + ".display('" + base.SelectItemScriptName + "', '" + toolbarID + "', " + text + ", '" + text2 + "');";
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "DisplayTablist_" + ClientID, script);
		PopulateMembershipTabsinAdder();
	}

	private void PopulateMembershipTabsinAdder()
	{
		List<SerializableTab> list = new List<SerializableTab>();
		if (m_lstHarvested.Count > 0)
		{
			m_lstHarvested.Sort(SerializableTab.CompareSerializableTabs);
			foreach (SerializableTab item in m_lstHarvested)
			{
				if (!m_dictAlreadyTracked.ContainsKey(item.Pair.uri))
				{
					list.Add(item);
				}
			}
		}
		m_adder.PrepareToRender(list);
	}
}
