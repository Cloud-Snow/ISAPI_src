using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.DocumentManagement.DocumentSets;
using Microsoft.Office.DocumentManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Provides the base class for document set web parts.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class DocumentSetBaseWebPart : WebPart
{
	private SPListItem m_docSetItem;

	/// <summary>Specifies the folder of the list item that carries this control.</summary>
	protected SPFolder m_docSetFolder;

	/// <summary>Specifies the parent list of the list item that carries this control.</summary>
	protected SPList m_docSetList;

	/// <summary>Gets the list item that carries this control.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the list item that carries this control.</returns>
	protected SPListItem DocumentSetItem
	{
		get
		{
			if (m_docSetItem == null)
			{
				if (SPContext.Current != null && SPContext.Current.ListItem != null && SPContext.Current.ListItem.ContentTypeId.IsChildOf(DlcContentTypeIds.DocumentSet))
				{
					m_docSetItem = SPContext.Current.ListItem;
				}
				if (m_docSetItem == null)
				{
					if (DocumentSetParentList != null && ViewState["DocSetID"] != null)
					{
						m_docSetItem = DocumentSetParentList.GetItemById((int)ViewState["DocSetID"]);
					}
					else
					{
						try
						{
							SPFolder folder = SPContext.Current.List.ParentWeb.GetFolder(HttpContext.Current.Request.QueryString["RootFolder"]);
							m_docSetItem = DocumentSet.FindParentDocumentSet(folder.Item)?.Item;
						}
						catch (NullReferenceException)
						{
						}
						catch (ArgumentNullException)
						{
						}
					}
				}
				else
				{
					ViewState["DocSetID"] = m_docSetItem.ID;
				}
			}
			return m_docSetItem;
		}
	}

	/// <summary>Gets the folder of the list item that carries this control.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPFolder" /> object that represents the folder of the list item that carries this control.</returns>
	protected SPFolder DocumentSetFolder
	{
		get
		{
			if (m_docSetFolder == null && DocumentSetItem != null)
			{
				m_docSetFolder = DocumentSetItem.Folder;
			}
			return m_docSetFolder;
		}
	}

	/// <summary>Gets the parent list of the list item that carries this control.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the parent list of the list item that carries this control.</returns>
	protected SPList DocumentSetParentList
	{
		get
		{
			if (m_docSetList == null)
			{
				m_docSetList = SPContext.Current.List;
				if (m_docSetList == null)
				{
					if (ViewState["DocSetListID"] != null)
					{
						m_docSetList = SPContext.Current.Web.Lists[new Guid((string)ViewState["DocSetListID"])];
					}
				}
				else
				{
					ViewState["DocSetListID"] = m_docSetList.ID;
				}
			}
			return m_docSetList;
		}
	}

	/// <summary>Initializes an instance of a <see cref="T:Microsoft.Office.Server.WebControls.DocumentSetBaseWebPart" /> object.</summary>
	public DocumentSetBaseWebPart()
	{
		base.UseDefaultStyles = false;
	}
}
