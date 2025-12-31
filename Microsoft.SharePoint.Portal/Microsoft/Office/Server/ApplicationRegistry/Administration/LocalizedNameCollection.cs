using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>Represents a collection of localized names.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LocalizedNameCollection : IEnumerable<LocalizedName>, IEnumerable
{
	internal const string SpGetLocalizedNamesForMetadataObject = "proc_ar_GetAllLocalizedNamesForMetadataObjectWithCount";

	internal const string SpDeleteLocalizedNameForMetadataObjectByLCID = "proc_ar_DeleteLocalizedNameForMetadataObjectByLCID";

	internal const string SpDeleteLocalizedNamesByMetadataObjectId = "proc_ar_DeleteLocalizedNamesByMetadataObjectId";

	internal const string SpAddOrInsertLocalizedNameForMetadataObjectId = "proc_ar_AddOrInsertLocalizedNameForMetadataObjectId";

	private const string ColNameLocalizedName = "LocalizedName";

	private const string ColNameLcid = "LCID";

	private MetadataObject metadataObject;

	private IList<LocalizedName> localizedNames;

	internal LocalizedNameCollection(MetadataObject metadataObject)
	{
		if (metadataObject == null)
		{
			throw new ArgumentNullException("metadataObject");
		}
		this.metadataObject = metadataObject;
		localizedNames = new List<LocalizedName>();
	}

	/// <summary>Gets the enumerator to navigate through the collection.</summary>
	/// <returns>An IEnumerator object.</returns>
	public IEnumerator<LocalizedName> GetEnumerator()
	{
		EnsureLocalizedNames();
		return localizedNames.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return ((IEnumerable<LocalizedName>)this).GetEnumerator();
	}

	/// <summary>Removes all the localized names from the collection.</summary>
	public void Clear()
	{
		FormDigestWrapper.ValidateFormDigest();
		if (metadataObject is AccessControlledMetadataObject accessControlledMetadataObject && !accessControlledMetadataObject.GetAccessControlList().AccessCheck(BdcRights.Edit))
		{
			throw new AccessDeniedException(accessControlledMetadataObject.GetAccessControlList(), accessControlledMetadataObject.GetType(), accessControlledMetadataObject.Name);
		}
		SqlCommand sqlCommand = new SqlCommand("proc_ar_DeleteLocalizedNamesByMetadataObjectId");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = new SqlParameter("@MetadataObjectId ", metadataObject.Id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter();
		sqlParameter.ParameterName = "@ErrorCode";
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlParameter.Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		sqlSession.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ErrorCode"].Value;
		switch (num)
		{
		case -2:
			throw new MetadataObjectNotFoundException(metadataObject.GetType(), "Id=" + metadataObject.Id);
		case 0:
			return;
		}
		throw new MetadataException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_GenericSqlError), new object[1] { num }), metadataObject.GetType());
	}

	/// <summary>Removes the localized name for the specified LCID from the collection.</summary>
	/// <param name="lcid">The LCID representing the language.</param>
	public void Remove(uint lcid)
	{
		FormDigestWrapper.ValidateFormDigest();
		if (metadataObject is AccessControlledMetadataObject accessControlledMetadataObject && !accessControlledMetadataObject.GetAccessControlList().AccessCheck(BdcRights.Edit))
		{
			throw new AccessDeniedException(accessControlledMetadataObject.GetAccessControlList(), accessControlledMetadataObject.GetType(), accessControlledMetadataObject.Name);
		}
		SqlCommand sqlCommand = new SqlCommand("proc_ar_DeleteLocalizedNameForMetadataObjectByLCID");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = new SqlParameter("@MetadataObjectId ", metadataObject.Id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter("@LCID", lcid);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter();
		sqlParameter.ParameterName = "@ErrorCode";
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlParameter.Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		sqlSession.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ErrorCode"].Value;
		switch (num)
		{
		case -2:
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_LocalizedNameCollectionAdmin_LocNameNotFound), new object[3] { lcid, metadataObject.Name, metadataObject.Id }));
		default:
			throw new MetadataException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_GenericSqlError), new object[1] { num }), metadataObject.GetType());
		case 0:
			break;
		}
	}

	/// <summary>Adds a new localized name to the collection.</summary>
	/// <param name="lcid">The LCID representing the language.</param>
	/// <param name="localizedName">The localized name.</param>
	public void Add(uint lcid, string localizedName)
	{
		FormDigestWrapper.ValidateFormDigest();
		if (string.IsNullOrEmpty(localizedName))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_Exception_LocalizedNameCollection_cs0), "localizedName");
		}
		if (metadataObject is AccessControlledMetadataObject accessControlledMetadataObject && !accessControlledMetadataObject.GetAccessControlList().AccessCheck(BdcRights.Edit))
		{
			throw new AccessDeniedException(accessControlledMetadataObject.GetAccessControlList(), accessControlledMetadataObject.GetType(), accessControlledMetadataObject.Name);
		}
		SqlCommand sqlCommand = new SqlCommand("proc_ar_AddOrInsertLocalizedNameForMetadataObjectId");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = new SqlParameter("@LocalizedName", localizedName);
		sqlParameter.SqlDbType = SqlDbType.NVarChar;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter("@LCID", lcid);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter("@MetadataObjectId ", metadataObject.Id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		sqlParameter = new SqlParameter();
		sqlParameter.ParameterName = "@ErrorCode";
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlParameter.Direction = ParameterDirection.Output;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		sqlSession.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ErrorCode"].Value;
		if (num != 0)
		{
			throw new MetadataException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_GenericSqlError), new object[1] { num }), metadataObject.GetType());
		}
	}

	protected virtual void EnsureLocalizedNames()
	{
		localizedNames.Clear();
		SqlCommand sqlCommand = new SqlCommand("proc_ar_GetAllLocalizedNamesForMetadataObjectWithCount");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = new SqlParameter("@metadataObjectId", metadataObject.Id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		SqlDataReader sqlDataReader = null;
		try
		{
			sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			sqlDataReader.Read();
			sqlDataReader.NextResult();
			while (sqlDataReader.Read())
			{
				localizedNames.Add(new LocalizedName(Convert.ToUInt32((int)sqlDataReader["LCID"]), (string)sqlDataReader["LocalizedName"], metadataObject));
			}
		}
		finally
		{
			sqlDataReader?.Close();
		}
	}
}
