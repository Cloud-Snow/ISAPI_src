using System.Collections.Generic;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Used to track where a content type is used as the basis for another content type.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPContentTypeUsage
{
	private string m_strUrl;

	private bool m_bIsUrlToList;

	private SPContentTypeId m_ctid;

	/// <summary>Gets the identifier of the derived content type.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPContentTypeId" /> object.</returns>
	public SPContentTypeId Id => m_ctid;

	/// <summary>Gets the Uniform Resource Locator (URL) for the content type.</summary>
	/// <returns>A string that contains a server-relative URL.</returns>
	public string Url => m_strUrl;

	/// <summary>Returns a Boolean that indicates whether the value of the <see cref="P:Microsoft.SharePoint.SPContentTypeUsage.Url" /> property is a Uniform Resource Locator (URL) to a list.</summary>
	/// <returns>true if the Url property contains a server-relative URL to the root folder of a list; otherwise, false.</returns>
	public bool IsUrlToList => m_bIsUrlToList;

	private SPContentTypeUsage()
	{
	}

	/// <summary>Returns a list of <see cref="T:Microsoft.SharePoint.SPContentTypeUsage" /> objects with information about where the specified content type is in use.</summary>
	/// <returns>An <see cref="T:System.Collections.Generic.IList`1" /> collection of SPContentTypeUsage objects.</returns>
	/// <param name="contentType">An <see cref="T:Microsoft.SharePoint.SPContentType" /> object that represents the content type to be tracked.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.InterfaceType)]
	public static IList<SPContentTypeUsage> GetUsages(SPContentType contentType)
	{
		SPWeb web = contentType.Web;
		List<SPContentTypeUsage> list = new List<SPContentTypeUsage>();
		SPSite site = web.Site;
		SPContentTypeId id = contentType.Id;
		if (contentType.List != null)
		{
			SPContentTypeUsage sPContentTypeUsage = new SPContentTypeUsage();
			sPContentTypeUsage.m_ctid = contentType.Id;
			sPContentTypeUsage.m_bIsUrlToList = true;
			sPContentTypeUsage.m_strUrl = contentType.List.RootFolder.ServerRelativeUrl;
			list.Add(sPContentTypeUsage);
		}
		else
		{
			using SPSqlCommand sPSqlCommand = new SPSqlCommand();
			sPSqlCommand.SetStoredProcedure("proc_ListContentTypeInUse");
			sPSqlCommand.Parameters.AddWithValue("@SiteId", site.ID);
			sPSqlCommand.Parameters.AddWithValue("@ContentTypeId", id.ToByteArray());
			using SqlDataReader sqlDataReader = site.SqlSession.ExecuteReader(sPSqlCommand);
			while (sqlDataReader.Read())
			{
				SPContentTypeUsage sPContentTypeUsage2 = new SPContentTypeUsage();
				sPContentTypeUsage2.m_ctid = new SPContentTypeId(sqlDataReader[0] as byte[]);
				sPContentTypeUsage2.m_bIsUrlToList = false;
				sPContentTypeUsage2.m_strUrl = "/" + (sqlDataReader[1] as string);
				list.Add(sPContentTypeUsage2);
			}
			if (sqlDataReader.NextResult())
			{
				while (sqlDataReader.Read())
				{
					SPContentTypeUsage sPContentTypeUsage3 = new SPContentTypeUsage();
					sPContentTypeUsage3.m_ctid = new SPContentTypeId(sqlDataReader[0] as byte[]);
					sPContentTypeUsage3.m_bIsUrlToList = true;
					sPContentTypeUsage3.m_strUrl = "/" + (sqlDataReader[1] as string);
					list.Add(sPContentTypeUsage3);
				}
			}
		}
		return list;
	}
}
