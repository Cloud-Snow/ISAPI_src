using System;
using Microsoft.SharePoint;

namespace Microsoft.Office.ConversionServices;

internal class UserRequestContext : IDisposable
{
	private bool m_newContext;

	private SPSite m_site;

	private SPWeb m_web;

	internal SPSite Site => m_site;

	internal SPWeb Web => m_web;

	internal SPList GetList(SPList list)
	{
		if (!m_newContext)
		{
			return list;
		}
		return m_web.GetList(list.RootFolder.ServerRelativeUrl);
	}

	internal SPFolder GetFolder(SPFolder folder)
	{
		if (!m_newContext)
		{
			return folder;
		}
		return m_web.GetFolder(folder.ServerRelativeUrl);
	}

	internal UserRequestContext(SPUserToken userToken, SPWeb web)
	{
		if (userToken == null || web.Site.UserToken == null || userToken.CompareUser(web.Site.UserToken))
		{
			m_web = web;
			m_site = web.Site;
		}
		else
		{
			m_newContext = true;
			m_site = new SPSite(web.Site.ID, userToken);
			m_web = m_site.OpenWeb(web.ID);
		}
	}

	internal UserRequestContext(SPUserToken userToken, string fileUrl)
	{
		m_newContext = true;
		if (userToken == null)
		{
			m_site = new SPSite(fileUrl);
		}
		else
		{
			m_site = new SPSite(fileUrl, userToken);
		}
		m_web = m_site.OpenWeb();
	}

	public void Dispose()
	{
		if (m_newContext)
		{
			if (m_site != null)
			{
				m_site.Dispose();
			}
			if (m_web != null)
			{
				m_web.Dispose();
			}
		}
	}
}
