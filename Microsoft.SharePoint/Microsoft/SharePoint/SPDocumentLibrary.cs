using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint;

/// <summary>Represents a document library in Windows SharePoint Services.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPDocumentLibrary : SPList
{
	internal const string FormsDirectoryName = "Forms";

	internal IList<SPCheckedOutFile> m_checkedOutFiles;

	public override bool UseFormsForDisplay
	{
		get
		{
			object obj = base.Properties["vti_UseFormsForDisplay"];
			if (obj == null)
			{
				return false;
			}
			if ((int)obj != 0)
			{
				return true;
			}
			return false;
		}
	}

	/// <summary>Gets the server-relative URL of the document template for the library.  </summary>
	/// <returns>A string that contains the URL. If the absolute URL to the document template is http://MyServer//MyWebSite/Shared Documents/Forms/template.doc, this property returns /MyWebSite/Shared Documents/Forms/template.doc.</returns>
	public string ServerRelativeDocumentTemplateUrl
	{
		get
		{
			EnsurePropsFresh();
			return (string)m_arrListProps[0u, m_iRow];
		}
	}

	internal override string DocumentTemplateUrl_Client
	{
		get
		{
			return ServerRelativeDocumentTemplateUrl;
		}
		set
		{
			DocumentTemplateUrl = value;
		}
	}

	/// <summary>Gets or sets the URL of the document template for the library relative to the Web site that contains the document library. </summary>
	/// <returns>A string that contains the URL, for example, Shared Documents/Forms/template.doc.</returns>
	public string DocumentTemplateUrl
	{
		get
		{
			object obj = m_ListAttributesDict["NewListTemplate"];
			string text;
			if (obj != null)
			{
				text = (string)obj;
			}
			else
			{
				EnsurePropsFresh();
				text = (string)m_arrListProps[0u, m_iRow];
			}
			if (text != null && text.Length > 0)
			{
				return SPUtility.ConvertToServiceRelUrl(text, base.ParentWebUrl);
			}
			return text;
		}
		set
		{
			string text = value;
			if (text != null && text.Length > 0 && !SPUtility.StsStartsWith(text, "/"))
			{
				try
				{
					text = base.ParentWeb.GetServerRelativeUrlFromUrl(text);
				}
				catch (ArgumentException)
				{
					throw new ArgumentException(SPResource.GetString("InvalidDoclibTemplateUrl", "\n\n"));
				}
			}
			m_arrListProps[0u, m_iRow] = text;
			m_ListAttributesDict["NewListTemplate"] = text;
		}
	}

	/// <summary>Gets a Boolean value that indicates whether the document library is a gallery, such as for site templates, list templates, Web Parts, or Master Pages.</summary>
	/// <returns>true if the document library is a gallery; otherwise, false.</returns>
	public bool IsCatalog
	{
		get
		{
			return (base.Flags & 0x10) != 0;
		}
		set
		{
		}
	}

	internal override bool IsCatalog_Client => IsCatalog;

	/// <summary>Gets or sets the path for the public folder that contains the e-mail items inserted in the document library. </summary>
	/// <returns>A string that contains the path.</returns>
	[Obsolete("E-Mail Inserts have been removed from WSS V3.")]
	public string EmailInsertsFolder
	{
		get
		{
			return null;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets a setting indicating whether thumbnail images will be extracted during document parsing.</summary>
	/// <returns>Returns a <see cref="T:System.Boolean" /> indicating whether thumbnails will be extracted.</returns>
	public bool ThumbnailsEnabled
	{
		get
		{
			return (base.Flags & 0x1000000) != 0;
		}
		set
		{
			if (value)
			{
				base.Flags |= 16777216uL;
			}
			else
			{
				base.Flags &= 18446744073692774399uL;
			}
			m_ListAttributesDict["EnableThumbnails"] = value;
		}
	}

	/// <summary>The size of a thumbnail image in the image gallery.</summary>
	/// <returns> Returns <see cref="T:System.Int32" /> indicating the size of a thumbnail images.</returns>
	public int ThumbnailSize
	{
		get
		{
			return (int)((m_arrListProps[16u, m_iRow] == null) ? ((object)0) : m_arrListProps[16u, m_iRow]);
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_arrListProps[16u, m_iRow] = value;
			m_ListAttributesDict["ThumbnailSize"] = value;
		}
	}

	/// <summary>The width of a web image in the document library. </summary>
	/// <returns>Returns an <see cref="T:System.Int32" /> indicating the size of a thumbnail image in the document library.</returns>
	public int WebImageWidth
	{
		get
		{
			return (int)((m_arrListProps[17u, m_iRow] == null) ? ((object)0) : m_arrListProps[17u, m_iRow]);
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_arrListProps[17u, m_iRow] = value;
			m_ListAttributesDict["WebImageWidth"] = value;
		}
	}

	/// <summary> The height of a web image in the document library. </summary>
	/// <returns>Returns an <see cref="T:System.Int32" /> indicating the height of a web image in the document library.</returns>
	public int WebImageHeight
	{
		get
		{
			return (int)((m_arrListProps[18u, m_iRow] == null) ? ((object)0) : m_arrListProps[18u, m_iRow]);
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			m_arrListProps[18u, m_iRow] = value;
			m_ListAttributesDict["WebImageHeight"] = value;
		}
	}

	/// <summary>Gets the collection of files that are checked out of the document library.  </summary>
	/// <returns>A System.Collections.Generic.IList collection of <see cref="T:Microsoft.SharePoint.SPCheckedOutFile" /> objects representing the files that are checked out. </returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	public IList<SPCheckedOutFile> CheckedOutFiles
	{
		get
		{
			using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.Min, this))
			{
				if (m_checkedOutFiles != null)
				{
					return m_checkedOutFiles;
				}
				SPSite site = base.ParentWeb.Site;
				SqlSession sqlSession = site.SqlSession;
				List<SPCheckedOutFile> list = new List<SPCheckedOutFile>();
				string listUrl = SPUtility.ServerUrlToStoreUrl(base.RootFolderUrl);
				using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetListCheckedOutFiles(site.ID, listUrl))
				{
					using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sPSqlCommand);
					while (sqlDataReader.Read())
					{
						TypeCode typeCode = Type.GetTypeCode(sqlDataReader.GetFieldType(7));
						long length = ((typeCode == TypeCode.Int64) ? sqlDataReader.GetInt64(7) : sqlDataReader.GetInt32(7));
						list.Add(new SPCheckedOutFile(base.ParentWeb, this, sqlDataReader.GetString(0), sqlDataReader.GetString(1), sqlDataReader.GetInt32(2), sqlDataReader.GetInt32(3), sqlDataReader.GetString(4), sqlDataReader.GetString(5), sqlDataReader.GetDateTime(6), length));
					}
				}
				m_checkedOutFiles = list.AsReadOnly();
				return list;
			}
		}
	}

	internal SPDocumentLibrary(SPListCollection lists, object[,] arrListProps, uint iRow)
		: base(lists, arrListProps, iRow)
	{
		DocumentTemplateUrl = ServerRelativeDocumentTemplateUrl;
	}

	/// <summary>Returns a collection of items from the document library based on the specified view and folder. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemCollection" /> object that represents the documents.</returns>
	/// <param name="view">An <see cref="T:Microsoft.SharePoint.SPView" /> object representing the view through which to retrieve items from the document library.</param>
	/// <param name="folder">An <see cref="T:Microsoft.SharePoint.SPFolder" /> object representing the folder from which to retrieve items. If null, returns items in the root folder of the list.</param>
	public SPListItemCollection GetItemsInFolder(SPView view, SPFolder folder)
	{
		SPQuery sPQuery = new SPQuery();
		sPQuery.Folder = folder;
		if (view == null)
		{
			return GetItems(sPQuery);
		}
		return GetItems(sPQuery, view.InternalName);
	}

	internal void TakeOverCheckedOutFile(string serverRelativeUrl)
	{
		if (serverRelativeUrl == null || serverRelativeUrl.Length == 0)
		{
			throw new ArgumentException(SPUtility.GetStringNullOrEmptyMessage("serverRelativeUrl"));
		}
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.TakeOverCheckedOutFiles, this))
		{
			Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(serverRelativeUrl, out var dirName, out var leafName);
			SPSite site = base.ParentWeb.Site;
			SqlSession sqlSession = site.SqlSession;
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_TakeOverCheckOut(site.ID, base.ID, dirName, leafName, base.ParentWeb.CurrentUser.ID);
			sqlSession.ExecuteNonQuery(sPSqlCommand);
			if (sPSqlCommand.ReturnValue != 0)
			{
				throw new SPException(SPResource.GetString("TakeOverCheckOutError"));
			}
		}
		m_checkedOutFiles = null;
	}

	internal void TakeOverCheckedOutFiles(ICollection serverRelativeUrls)
	{
		if (serverRelativeUrls == null)
		{
			throw new ArgumentNullException("serverRelativeUrls");
		}
		if (serverRelativeUrls.Count == 0)
		{
			return;
		}
		if (serverRelativeUrls.Count > base.ParentWeb.Site.WebApplication.MaxItemsPerThrottledOperation)
		{
			ULS.SendTraceTag(8156483u, ULSCat.msoulscat_WSS_Performance, ULSTraceLevel.Medium, "Operation throttled: too many files ({0}) specified for TakeOverCheckedOutFiles.", serverRelativeUrls.Count);
			throw new SPQueryThrottledException();
		}
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.TakeOverCheckedOutFiles, this))
		{
			SPSite site = base.ParentWeb.Site;
			SqlSession sqlSession = site.SqlSession;
			using SPSqlCommand sPSqlCommand = new SPSqlCommand();
			sPSqlCommand.SetQuery("SET @Processed = -1; DECLARE @Ret int;");
			sPSqlCommand.Parameters.AddWithValue("@SiteId", site.ID);
			sPSqlCommand.Parameters.AddWithValue("@ListId", base.ID);
			sPSqlCommand.Parameters.AddWithValue("@UserId", base.ParentWeb.CurrentUser.ID);
			int num = 0;
			foreach (string serverRelativeUrl in serverRelativeUrls)
			{
				if (serverRelativeUrl == null || serverRelativeUrl.Length == 0 || serverRelativeUrl.Length > 256)
				{
					throw new ArgumentOutOfRangeException("serverRelativeUrls");
				}
				Microsoft.SharePoint.WebPartPages.Utility.SplitUrl(serverRelativeUrl, out var dirName, out var leafName);
				string text2 = "@DirName" + num.ToString(CultureInfo.InvariantCulture);
				string text3 = "@LeafName" + num.ToString(CultureInfo.InvariantCulture);
				sPSqlCommand.AppendQuery("EXEC @Ret = proc_TakeOverCheckOut @SiteId, @ListId, ");
				sPSqlCommand.AppendQuery(text2);
				sPSqlCommand.AppendQuery(",");
				sPSqlCommand.AppendQuery(text3);
				sPSqlCommand.AppendQuery(", @UserId; IF (@Ret <> 0) BEGIN SET @Processed = ");
				sPSqlCommand.AppendInt(num);
				sPSqlCommand.AppendQuery("; GOTO cleanup; END;");
				sPSqlCommand.Parameters.AddWithValue(text2, dirName);
				sPSqlCommand.Parameters.AddWithValue(text3, leafName);
				num++;
			}
			SqlParameter sqlParameter = sPSqlCommand.Parameters.Add("@Processed", SqlDbType.Int);
			sqlParameter.Direction = ParameterDirection.Output;
			sPSqlCommand.AppendQuery("cleanup:");
			sqlSession.ExecuteNonQuery(sPSqlCommand);
			int num2 = (int)sqlParameter.Value;
			if (num2 != -1)
			{
				if (num2 > 0)
				{
					m_checkedOutFiles = null;
				}
				throw new SPException(SPResource.GetString("TakeOverCheckOutError"));
			}
		}
		m_checkedOutFiles = null;
	}
}
