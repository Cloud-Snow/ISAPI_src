using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint;

/// <summary>Provides information about the current context that is needed for interaction between mobile devices and Windows SharePoint Services 3.0 Web sites. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileContext
{
	private SPContext m_spcontext;

	private Guid m_viewid = Guid.Empty;

	private SPView m_view;

	private PAGETYPE m_pagetype = PAGETYPE.PAGE_INVALID;

	private SPListCollection m_CachedListCollection;

	private string m_MarkupLanguage = string.Empty;

	private SPControlMode m_controlmode;

	private string m_rootfolderurl;

	private string m_currentfolderurl;

	private SPFolder m_folder;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPContext" /> object that has this <see cref="T:Microsoft.SharePoint.SPMobileContext" /> object as its <see cref="P:Microsoft.SharePoint.SPContext.MobileContext" /> property. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPContext" /> object that is the parent of the <see cref="T:Microsoft.SharePoint.SPMobileContext" /> object.</returns>
	protected SPContext ParentSPContext => m_spcontext;

	/// <summary>Gets the current HTTP request context. </summary>
	/// <returns>An <see cref="T:System.Web.HttpContext" /> object that provides information about the context of the current request.</returns>
	protected HttpContext ParentHttpContext => ParentSPContext.HttpRequestContext;

	/// <summary>Gets the identifier of the current mobile view of the current list item. </summary>
	/// <returns>A <see cref="T:System.Guid" /> that specifies the current mobile list view.</returns>
	public virtual Guid ViewId
	{
		get
		{
			if (m_viewid == Guid.Empty)
			{
				m_viewid = SPRequestParameterUtility.TryGetValue<Guid>(ParentHttpContext.Request, "View");
			}
			return m_viewid;
		}
	}

	/// <summary>Gets the current mobile view of the list that contains the current list item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPView" /> that represents a valid mobile view of the list. </returns>
	public virtual SPView View
	{
		get
		{
			SPList list = ParentSPContext.List;
			if (m_view == null && list != null)
			{
				if (ViewId != Guid.Empty)
				{
					try
					{
						m_view = list.Views[ViewId];
					}
					catch (ArgumentException)
					{
					}
				}
				if (m_view == null || SPMobileUtility.IsViewExcluded(m_view, ParentSPContext))
				{
					m_view = SPMobileUtility.GetMobileViewFromList(list, ParentSPContext);
				}
			}
			return m_view;
		}
		set
		{
			m_view = value;
		}
	}

	/// <summary>Gets a value that specifies the type of page. </summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.PAGETYPE" /> value that specifies the type of the current page. </returns>
	public virtual PAGETYPE PageType
	{
		get
		{
			return m_pagetype;
		}
		set
		{
			m_pagetype = value;
		}
	}

	internal SPListCollection CachedListCollection => m_CachedListCollection;

	/// <summary>Gets or sets the name of the markup language used by the mobile device. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the markup language such as "html32", "chtml10", "xhtml-mp", or "wml11".</returns>
	public string MarkupLanguage
	{
		get
		{
			return m_MarkupLanguage;
		}
		set
		{
			m_MarkupLanguage = value;
		}
	}

	/// <summary>Gets the control mode of the current page or form: Display, New, or Edit. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.WebControls.SPControlMode" /> that specifies whether the current form is for displaying, creating, or editing a list item. </returns>
	public SPControlMode ControlMode
	{
		get
		{
			if (m_controlmode == SPControlMode.Invalid)
			{
				switch (PageType)
				{
				case PAGETYPE.PAGE_NEWFORM:
					m_controlmode = SPControlMode.New;
					break;
				case PAGETYPE.PAGE_EDITFORM:
				case PAGETYPE.PAGE_EDITFORMDIALOG:
					m_controlmode = SPControlMode.Edit;
					break;
				case PAGETYPE.PAGE_INVALID:
				case PAGETYPE.PAGE_DEFAULTVIEW:
				case PAGETYPE.PAGE_DIALOGVIEW:
				case PAGETYPE.PAGE_VIEW:
				case PAGETYPE.PAGE_DISPLAYFORM:
					m_controlmode = SPControlMode.Display;
					break;
				}
			}
			return m_controlmode;
		}
	}

	/// <summary>Gets a value that indicates whether the current page is one of the three basic types of forms: Display, New, or Edit. </summary>
	/// <returns>true if the current page is a form; otherwise, false. </returns>
	public virtual bool IsForm
	{
		get
		{
			if (PageType == PAGETYPE.PAGE_NEWFORM || PageType == PAGETYPE.PAGE_EDITFORM || PageType == PAGETYPE.PAGE_DISPLAYFORM)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets a value that indicates whether the current page is a list view page, instead of a form.</summary>
	/// <returns>true if the current page is a list view page; otherwise, false. </returns>
	public virtual bool IsView => PageType == PAGETYPE.PAGE_VIEW;

	/// <summary>Gets a value that indicates whether the current folder has a parent folder. </summary>
	/// <returns>true if the current folder has a parent folder; otherwise, false. </returns>
	public virtual bool IsInSubFolder
	{
		get
		{
			if (View != null && View.Scope != SPViewScope.Recursive && RootFolderUrl != CurrentFolderUrl)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets the URL of the highest contain folder for the current list item. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the top-level folder that contains the current list item.</returns>
	public virtual string RootFolderUrl
	{
		get
		{
			if (string.IsNullOrEmpty(m_rootfolderurl) && (IsView || IsForm))
			{
				m_rootfolderurl = View.ParentList.RootFolderUrl;
			}
			return m_rootfolderurl;
		}
	}

	/// <summary>Gets the URL of the current folder. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the URL of the current folder.</returns>
	public virtual string CurrentFolderUrl
	{
		get
		{
			if (string.IsNullOrEmpty(m_currentfolderurl) && (IsView || IsForm) && ParentSPContext != null && ParentSPContext.FormContext != null)
			{
				string rootFolderUrl = ParentSPContext.FormContext.RootFolderUrl;
				if (!string.IsNullOrEmpty(rootFolderUrl))
				{
					m_currentfolderurl = HttpUtility.UrlDecode(rootFolderUrl);
				}
			}
			return m_currentfolderurl;
		}
	}

	/// <summary>Gets the current folder. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the current folder.</returns>
	public SPFolder CurrentFolder
	{
		get
		{
			if (m_folder == null && !string.IsNullOrEmpty(CurrentFolderUrl) && (IsView || IsForm))
			{
				m_folder = ParentSPContext.Web.GetFolder(CurrentFolderUrl);
			}
			return m_folder;
		}
	}

	internal SPMobileContext(SPContext spcontext)
	{
		m_spcontext = spcontext;
	}

	internal void RefreshCachedLists(SPWeb web)
	{
		if (web != null)
		{
			m_CachedListCollection = new SPListCollection(web);
			m_CachedListCollection.IncludeMobileDefaultViewUrl = true;
		}
	}
}
