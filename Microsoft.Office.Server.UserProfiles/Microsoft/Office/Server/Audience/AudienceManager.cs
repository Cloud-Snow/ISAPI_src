using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Data.SqlClient;
using System.DirectoryServices;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using System.Text.RegularExpressions;
using System.Web;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents the entry point for the audience classes.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceManager : IRuntimeFilter2, IRuntimeFilter
{
	private AudienceAccessRights m_AccessRights;

	private bool m_AudienceLeftContentListLoad;

	private bool m_AudienceOperatorListLoad;

	private ArrayList m_AudienceLeftContentList;

	private Hashtable m_AudienceLeftContentHashList;

	private ArrayList m_AudienceOperatorList;

	private ArrayList[] m_AudienceOperatorLooup;

	private Hashtable m_AudienceOperatorHashList;

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	private bool m_UserProfileApplicationAvailable;

	private bool m_AccountNameLookupDisabled;

	/// <summary>Gets a new GUID for a user in the Everyone Global Audience.</summary>
	/// <returns>A GUID for a user in the Everyone Global Audience.</returns>
	public static readonly Guid GUID_AllPortalUser = new Guid(Microsoft.Office.Server.Audience.AudienceGlobal.AUDIENCEGUID_EVERYONE);

	internal Guid PartitionID => m_partitionID;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => m_UserProfileApplicationProxy;

	internal bool AccountNameLookupDisabled
	{
		set
		{
			m_AccountNameLookupDisabled = value;
		}
	}

	/// <summary>Gets the reference to the <see cref="T:Microsoft.SharePoint.Portal.PortalContext" /> object with which this object was initialized.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.SharePoint.Portal.PortalContext" />. Reference to an instance of the PortalContext object with which this instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceManager" /> object was initialized. </returns>
	[Obsolete("Use SPServiceContext instead.")]
	public ServerContext CurrentServerContext => null;

	/// <summary>Gets the URL for the current site.</summary>
	/// <returns>String that represents the URL for the current site.</returns>
	[Obsolete("SiteURL property is obsolete")]
	public string SiteURL => string.Empty;

	/// <summary>Gets the globally unique identifier (GUID) for the current site.</summary>
	/// <returns>System.Guid object that represents the GUID for the current site.</returns>
	[Obsolete("SiteGuid property is obsolete")]
	public Guid SiteGuid => Guid.Empty;

	internal AudienceSiteCollection AudienceSites
	{
		get
		{
			Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_UserProfileApplicationProxy);
			return new AudienceSiteCollection(this);
		}
	}

	/// <summary>Gets the collection of <see cref="T:Microsoft.Office.Server.Audience.Audience" /> objects for the current site.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.Office.Server.Audience.AudienceCollection" /> collection of <see cref="T:Microsoft.Office.Server.Audience.Audience" /> objects that are associated with the current site.</returns>
	public AudienceCollection Audiences
	{
		get
		{
			if (!m_UserProfileApplicationAvailable)
			{
				throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
			}
			AudienceSiteInfo audienceSiteInfo = new AudienceSiteInfo(m_UserProfileApplicationProxy, m_AccessRights);
			return new AudienceCollection(this, audienceSiteInfo);
		}
	}

	/// <summary>Gets an ArrayList object of <see cref="T:Microsoft.Office.Server.Audience.AudienceLeftContent" /> objects.</summary>
	/// <returns>System.Collections.ArrayList object that represents a list of <see cref="T:Microsoft.Office.Server.Audience.AudienceLeftContent" /> objects associated with the current audience. </returns>
	public ArrayList AudienceLeftContentList
	{
		get
		{
			if (!m_UserProfileApplicationAvailable)
			{
				throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
			}
			if (!m_AudienceLeftContentListLoad)
			{
				_LoadAudienceLeftContentList();
			}
			return m_AudienceLeftContentList;
		}
	}

	/// <summary>Gets an ArrayList object that contains references to <see cref="T:Microsoft.Office.Server.Audience.AudienceOperator" /> objects.</summary>
	/// <returns>System.Collections.ArrayList object that represents a list of <see cref="T:Microsoft.Office.Server.Audience.AudienceOperator" /> objects associated with this audience.</returns>
	public ArrayList AudienceOperatorList
	{
		get
		{
			if (!m_UserProfileApplicationAvailable)
			{
				throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
			}
			if (!m_AudienceOperatorListLoad)
			{
				_LoadAudienceOperatorList();
			}
			return m_AudienceOperatorList;
		}
	}

	private void _LoadAudienceLeftContentList()
	{
		string displayName = null;
		string text = null;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_GetEveryoneString);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				displayName = (string)sqlDataReader["LocalizedMsg"];
			}
		}
		catch (SqlException ex)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs0"), new object[1] { ex.Number.ToString(NumberFormatInfo.InvariantInfo) });
			throw new AudienceOperatorException(text);
		}
		catch (Exception ex2)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs1"), new object[1] { ex2.Message });
			throw new AudienceOperatorException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
		text = null;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy = m_UserProfileApplicationProxy;
		ProfilePropertyManager profilePropertyManager = null;
		if (userProfileApplicationProxy != null)
		{
			profilePropertyManager = userProfileApplicationProxy.GetProfilePropertyManager(PartitionID);
		}
		ProfileSubtypePropertyManager profileSubtypePropertyManager = null;
		if (profilePropertyManager != null)
		{
			profileSubtypePropertyManager = profilePropertyManager.GetProfileSubtypeProperties("UserProfile");
		}
		if (profileSubtypePropertyManager != null)
		{
			bool flag = true;
			foreach (ProfileSubtypeProperty item in profileSubtypePropertyManager)
			{
				if (flag)
				{
					m_AudienceLeftContentList = new ArrayList(2);
					m_AudienceLeftContentHashList = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
					if (m_AudienceLeftContentList != null)
					{
						AudienceLeftContent value = new AudienceLeftContent(Microsoft.Office.Server.Audience.AudienceGlobal.DL, Microsoft.Office.Server.Audience.AudienceGlobal.DLEVERYONEUNDER_DATATYPE, displayName, "nvarchar", Microsoft.Office.Server.Audience.AudienceGlobal.MAX_NVARCHAR_LENGTH, bProperty: false, IsPerson: false, IsTaxonomic: false);
						m_AudienceLeftContentList.Add(value);
						m_AudienceLeftContentHashList.Add(Microsoft.Office.Server.Audience.AudienceGlobal.DL, value);
						value = new AudienceLeftContent(Microsoft.Office.Server.Audience.AudienceGlobal.EVERYONEUNDER, Microsoft.Office.Server.Audience.AudienceGlobal.DLEVERYONEUNDER_DATATYPE, displayName, "nvarchar", Microsoft.Office.Server.Audience.AudienceGlobal.MAX_NVARCHAR_LENGTH, bProperty: false, IsPerson: true, IsTaxonomic: false);
						m_AudienceLeftContentList.Add(value);
						m_AudienceLeftContentHashList.Add(Microsoft.Office.Server.Audience.AudienceGlobal.EVERYONEUNDER, value);
					}
					flag = false;
				}
				if (StringSupport.StringCompareInvariantCulture(item.Name, Microsoft.Office.Server.Audience.AudienceGlobal.PROPERTYNAME_ADGUID, ignoreCase: true) != 0 && StringSupport.StringCompareInvariantCulture(item.Name, Microsoft.Office.Server.Audience.AudienceGlobal.PROPERTYNAME_USERPROFILE_GUID, ignoreCase: true) != 0 && StringSupport.StringCompareInvariantCulture(item.Name, Microsoft.Office.Server.Audience.AudienceGlobal.PROPERTYNAME_SID, ignoreCase: true) != 0 && StringSupport.StringCompareInvariantCulture(item.Name, Microsoft.Office.Server.Audience.AudienceGlobal.PROPERTYNAME_DIRECTREPORTS, ignoreCase: true) != 0 && StringSupport.StringCompareInvariantCulture(item.Name, Microsoft.Office.Server.Audience.AudienceGlobal.PROPERTYNAME_QUICKLINKS, ignoreCase: true) != 0 && item.PrivacyPolicy != PrivacyPolicy.Disabled && !item.CoreProperty.IsAuxiliary && !item.TypeProperty.IsSection)
				{
					int length = item.CoreProperty.Length;
					bool isPerson = item.CoreProperty.DataTypes[item.CoreProperty.Type].IsPerson;
					bool isTaxonomic = item.CoreProperty.IsTaxonomic;
					AudienceLeftContent value = new AudienceLeftContent(item.Name, item.CoreProperty.DataTypes[item.CoreProperty.Type].Name, item.DisplayName, item.CoreProperty.DataTypes[item.CoreProperty.Type].SqlType, length, bProperty: true, isPerson, isTaxonomic);
					m_AudienceLeftContentList.Add(value);
					m_AudienceLeftContentHashList.Add(item.Name, value);
				}
			}
		}
		if (m_AudienceLeftContentList == null)
		{
			throw new AudienceNoContentException(StringResourceManager.GetString("Exception_AudienceManager_cs2"));
		}
		m_AudienceLeftContentListLoad = true;
	}

	private void _LoadAudienceOperatorList()
	{
		string text = null;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_GetOrgleOperatorList);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				bool flag = true;
				while (sqlDataReader.Read())
				{
					if (flag)
					{
						m_AudienceOperatorList = new ArrayList();
						m_AudienceOperatorLooup = new ArrayList[9];
						for (int i = 0; i < 9; i = checked(i + 1))
						{
							m_AudienceOperatorLooup[i] = new ArrayList();
						}
						flag = false;
					}
					AudienceOperator value = new AudienceOperator((string)sqlDataReader["OrgleOpName"], (string)sqlDataReader["OrgleOp"], (bool)sqlDataReader["bNot"], (bool)sqlDataReader["bGroupOp"]);
					m_AudienceOperatorList.Add(value);
					if (StringSupport.StringCompareInvariantCulture((string)sqlDataReader["OrgleOp"], Microsoft.Office.Server.Audience.AudienceGlobal.BELONGSTODL_OPERATOR, ignoreCase: true) == 0)
					{
						m_AudienceOperatorLooup[0].Add(value);
					}
					else if (StringSupport.StringCompareInvariantCulture((string)sqlDataReader["OrgleOp"], Microsoft.Office.Server.Audience.AudienceGlobal.EVERYONEUNDER_OPERATOR, ignoreCase: true) == 0)
					{
						m_AudienceOperatorLooup[1].Add(value);
					}
					else if (StringSupport.StringCompareInvariantCulture((string)sqlDataReader["OrgleOp"], Microsoft.Office.Server.Audience.AudienceGlobal.CONTAINS_OPERATOR, ignoreCase: true) == 0)
					{
						m_AudienceOperatorLooup[4].Add(value);
						m_AudienceOperatorLooup[7].Add(value);
						m_AudienceOperatorLooup[8].Add(value);
					}
					else if (!(bool)sqlDataReader["bGroupOp"])
					{
						switch ((string)sqlDataReader["OrgleOp"])
						{
						case "=":
							m_AudienceOperatorLooup[2].Add(value);
							m_AudienceOperatorLooup[3].Add(value);
							m_AudienceOperatorLooup[4].Add(value);
							m_AudienceOperatorLooup[5].Add(value);
							m_AudienceOperatorLooup[6].Add(value);
							break;
						case ">":
						case ">=":
						case "<":
						case "<=":
							m_AudienceOperatorLooup[2].Add(value);
							m_AudienceOperatorLooup[5].Add(value);
							break;
						}
					}
				}
			}
			if (m_AudienceOperatorList == null)
			{
				throw new AudienceNoContentException(StringResourceManager.GetString("Exception_AudienceManager_cs6"));
			}
		}
		catch (AudienceNoContentException)
		{
			text = StringResourceManager.GetString("Exception_AudienceManager_cs6");
			throw;
		}
		catch (SqlException ex2)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs7"), new object[1] { ex2.Number.ToString(NumberFormatInfo.InvariantInfo) });
			throw new AudienceNoContentException(text);
		}
		catch (Exception ex3)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs8"), new object[1] { ex3.Message });
			throw new AudienceNoContentException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
		m_AudienceOperatorListLoad = true;
	}

	internal Hashtable GetAudienceOperatorHashList()
	{
		if (!m_AudienceOperatorListLoad)
		{
			_LoadAudienceOperatorList();
		}
		if (m_AudienceOperatorHashList == null)
		{
			m_AudienceOperatorHashList = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
			if (m_AudienceOperatorHashList != null)
			{
				for (int i = 0; i < m_AudienceOperatorList.Count; i = checked(i + 1))
				{
					m_AudienceOperatorHashList.Add(((AudienceOperator)m_AudienceOperatorList[i]).OperatorName, (AudienceOperator)m_AudienceOperatorList[i]);
				}
			}
		}
		return m_AudienceOperatorHashList;
	}

	internal Hashtable GetAudienceLeftContentHashList()
	{
		if (!m_AudienceLeftContentListLoad)
		{
			_LoadAudienceLeftContentList();
		}
		if (m_AudienceLeftContentHashList == null)
		{
			m_AudienceLeftContentHashList = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
			if (m_AudienceLeftContentHashList != null)
			{
				for (int i = 0; i < m_AudienceLeftContentList.Count; i = checked(i + 1))
				{
					m_AudienceLeftContentHashList.Add(((AudienceLeftContent)m_AudienceLeftContentList[i]).DisplayName, (AudienceLeftContent)m_AudienceLeftContentList[i]);
				}
			}
		}
		return m_AudienceLeftContentHashList;
	}

	internal AudienceLeftContent CheckPropertyVal(AudienceLeftContent LeftContentItem, string PropertyName, ref string PropertyValue, bool bReload, bool bCheckAccountFormat)
	{
		if (bCheckAccountFormat)
		{
			int num = 1;
			if (SPClaimProviderManager.IsEncodedClaim(PropertyValue))
			{
				PropertyValue = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.EnsureWindowsLegacyAndClaimsEquivalence(PropertyValue);
			}
			else if (1 == num)
			{
				if (PropertyValue.IndexOf('\\') < 1)
				{
					throw new AudienceWrongAccountNameFormatException(StringResourceManager.GetString("Exception_AudienceManager_cs11"));
				}
				try
				{
					if (!m_AccountNameLookupDisabled)
					{
						Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSidFromAccount(PropertyValue, LeftContentItem.DataLength);
					}
				}
				catch (ArgumentException)
				{
					throw new AudienceWrongAccountNameFormatException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs12"), new object[1] { LeftContentItem.DataLength.ToString(NumberFormatInfo.InvariantInfo) }));
				}
				catch (Exception ex2)
				{
					throw new AudienceAccountNameNotResolvedException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs13"), new object[1] { ex2.Message }));
				}
			}
			else if (3 == num && PropertyValue.IndexOf('@') < 0)
			{
				throw new AudienceWrongAccountNameFormatException(StringResourceManager.GetString("Exception_AudienceManager_cs14"));
			}
		}
		if (StringSupport.StringCompareInvariantCulture(PropertyName, Microsoft.Office.Server.Audience.AudienceGlobal.EVERYONEUNDER, ignoreCase: true) != 0)
		{
			ConvertPropertyVal(LeftContentItem, PropertyName, ServerApplication.CurrentSiteCulture, CultureInfo.InvariantCulture, ref PropertyValue);
		}
		return LeftContentItem;
	}

	internal void ConvertPropertyVal(AudienceLeftContent LeftContentItem, string PropertyName, CultureInfo CultureSource, CultureInfo CultureDestination, ref string PropertyValue)
	{
		try
		{
			switch (LeftContentItem.DataType)
			{
			case "int":
			{
				int num = int.Parse(PropertyValue, NumberStyles.Integer | NumberStyles.AllowTrailingSign | NumberStyles.AllowThousands, CultureSource);
				PropertyValue = Convert.ToString(num, CultureDestination);
				break;
			}
			case "bigint":
			{
				long num3 = long.Parse(PropertyValue, NumberStyles.Integer | NumberStyles.AllowTrailingSign | NumberStyles.AllowThousands, CultureSource);
				PropertyValue = Convert.ToString(num3, CultureDestination);
				break;
			}
			case "smalldatetime":
			case "datetime":
			{
				DateTime dateTime = Convert.ToDateTime(PropertyValue, CultureInfo.InvariantCulture);
				if (dateTime.CompareTo(Microsoft.Office.Server.Audience.AudienceGlobal.SQLMinDateTime) < 0 || dateTime.CompareTo(Microsoft.Office.Server.Audience.AudienceGlobal.SQLMaxDateTime) > 0)
				{
					throw new AudienceDataValueOutOfRangeException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs15"), new object[1] { PropertyName }));
				}
				PropertyValue = Convert.ToString(dateTime, CultureInfo.InvariantCulture);
				break;
			}
			case "float":
			{
				double num2 = double.Parse(PropertyValue, NumberStyles.Number | NumberStyles.AllowExponent, CultureSource);
				PropertyValue = Convert.ToString(num2, CultureDestination);
				break;
			}
			case "bit":
				if (StringSupport.StringCompareInvariantCulture(PropertyValue.Trim(), "0", ignoreCase: true) != 0 && StringSupport.StringCompareInvariantCulture(PropertyValue.Trim(), "1", ignoreCase: true) != 0)
				{
					throw new AudienceDataValueOutOfRangeException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs16"), new object[1] { PropertyName }));
				}
				break;
			case "nvarchar":
			case "Email":
			case "Person":
			case "URL":
				if (PropertyValue.Length > LeftContentItem.DataLength && !LeftContentItem.IsTaxonomic)
				{
					throw new AudienceDataValueOutOfRangeException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs17"), new object[2]
					{
						PropertyName,
						LeftContentItem.DataLength.ToString(NumberFormatInfo.CurrentInfo)
					}));
				}
				break;
			case "unique identifier":
				if (!StringUtility.IsValidGuidFormat(PropertyValue))
				{
					throw new FormatException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_ConvertPropertyVal_ExpectedGuid"), new object[1] { PropertyValue }));
				}
				break;
			}
		}
		catch (ArgumentNullException ex)
		{
			throw new AudienceDataValueOutOfRangeException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs18"), new object[2] { PropertyName, ex.Message }));
		}
		catch (FormatException ex2)
		{
			throw new AudienceDataWrongFormatException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs19"), new object[2] { PropertyName, ex2.Message }));
		}
		catch (OverflowException ex3)
		{
			throw new AudienceDataValueOutOfRangeException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs20"), new object[2] { PropertyName, ex3.Message }));
		}
		catch (AudienceDataValueOutOfRangeException)
		{
			throw;
		}
		catch (Exception e)
		{
			throw new AudienceDataValueOutOfRangeException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs21"), new object[2] { PropertyName, LeftContentItem.DataType }), e);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceManager" /> class that connects to the site in the specified PortalContext object.</summary>
	/// <param name="serverContext">Reference to the PortalContext object that represents the portal site with which this instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceManager" /> object is associated.</param>
	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public AudienceManager(ServerContext serverContext)
		: this(serverContext?.ServiceContext)
	{
	}

	public AudienceManager(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext);
		if (proxy == null)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		Initialize(proxy, partitionID);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceManager" /> class.</summary>
	public AudienceManager()
	{
		SPServiceContext current = SPServiceContext.Current;
		if (Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsAvailable(current))
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(current);
			Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(current);
			Guid partitionID = rawPartitionID;
			Initialize(proxy, partitionID);
		}
	}

	internal AudienceManager(Microsoft.Office.Server.Administration.UserProfileApplication userProfileServiceApplication, Guid partitionID)
	{
		if (userProfileServiceApplication == null)
		{
			throw new ArgumentNullException("userProfileServiceApplication");
		}
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(userProfileServiceApplication);
		if (proxy == null)
		{
			throw new UserProfileException();
		}
		Initialize(proxy, partitionID);
	}

	internal AudienceManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (userProfileApplicationProxy == null)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		Initialize(userProfileApplicationProxy, partitionID);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		m_UserProfileApplicationAvailable = true;
		m_AccessRights = AudienceAccessRights.AUDIENCE_READWRITECREATE;
	}

	/// <summary>Gets a list of <see cref="T:Microsoft.Office.Server.Audience.AudienceOperator" /> objects that correspond to the specified operand.</summary>
	/// <returns>System.Collections.ArrayList object that represents a list of <see cref="T:Microsoft.Office.Server.Audience.AudienceOperator" /> objects.</returns>
	/// <param name="LeftContent">Operand portion of an audience rule.</param>
	public ArrayList GetAudienceOperator(string LeftContent)
	{
		if (!m_UserProfileApplicationAvailable)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		if (!m_AudienceLeftContentListLoad)
		{
			_LoadAudienceLeftContentList();
		}
		if (!m_AudienceOperatorListLoad)
		{
			_LoadAudienceOperatorList();
		}
		if (StringSupport.StringCompareInvariantCulture(Microsoft.Office.Server.Audience.AudienceGlobal.DL, LeftContent, ignoreCase: true) == 0)
		{
			return m_AudienceOperatorLooup[0];
		}
		if (StringSupport.StringCompareInvariantCulture(Microsoft.Office.Server.Audience.AudienceGlobal.EVERYONEUNDER, LeftContent, ignoreCase: true) == 0)
		{
			return m_AudienceOperatorLooup[1];
		}
		AudienceLeftContent audienceLeftContent = (AudienceLeftContent)m_AudienceLeftContentHashList[LeftContent];
		if (audienceLeftContent != null)
		{
			switch (audienceLeftContent.DataType)
			{
			case "int":
			case "bigint":
			case "float":
				return m_AudienceOperatorLooup[2];
			case "bit":
			case "uniqueidentifier":
				return m_AudienceOperatorLooup[3];
			case "nvarchar":
				if (audienceLeftContent.IsTaxonomic)
				{
					return m_AudienceOperatorLooup[8];
				}
				if (StringSupport.StringCompareInvariantCulture(audienceLeftContent.DataTypeName, Microsoft.Office.Server.Audience.AudienceGlobal.DATATYPENAME_HTML, ignoreCase: true) == 0)
				{
					return m_AudienceOperatorLooup[7];
				}
				return m_AudienceOperatorLooup[4];
			case "datetime":
				return m_AudienceOperatorLooup[5];
			default:
				return null;
			}
		}
		return null;
	}

	/// <summary>Gets a list of globally unique identifiers (GUIDs) for the audiences to which the current user belongs.</summary>
	/// <returns>System.Collections.ArrayList object that represents a list of GUIDs for audiences to which the current user belongs.</returns>
	/// <param name="needAudienceName">True if the AudienceName should be loaded, otherwise, false.</param>
	public ArrayList GetUserAudienceIDs(bool needAudienceName)
	{
		if (!m_UserProfileApplicationAvailable)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		return GetUserAudienceIDs(null, needAudienceName, null);
	}

	/// <summary>Gets a list of audience globally unique identifiers (GUIDs) for the specified user name.</summary>
	/// <returns>System.Collections.ArrayList object that represents a list of GUIDs for audiences for the specified user name and site.</returns>
	/// <param name="accountName">Microsoft Windows NT account name of a user. Contains both the domain and the user name. For example, Domain\user_name.</param>
	/// <param name="needAudienceName">True if the AudienceName should be loaded, otherwise, false.</param>
	/// <param name="web">A <see cref="T:Microsoft.SharePoint.SPWeb" /> object.</param>
	public ArrayList GetUserAudienceIDs(string accountName, bool needAudienceName, SPWeb web)
	{
		if (!m_UserProfileApplicationAvailable)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		return GetUserAudienceIDs(accountName, web, loadAudiences: true, loadSharePointGroups: true, loadMemberships: true);
	}

	internal ArrayList GetUserAudienceIDs(string accountName, SPWeb web, bool loadAudiences, bool loadSharePointGroups, bool loadMemberships)
	{
		string text = null;
		bool flag = null == accountName;
		try
		{
			if (accountName == null)
			{
				HttpContext current = HttpContext.Current;
				if (current != null && !current.User.Identity.IsAuthenticated && (web == null || web.AllowAnonymousAccess))
				{
					return null;
				}
				accountName = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetCurrentUserName();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1869313145u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "GetUserAudienceIDs::GetUserAudienceIDs() failed while retrieving currect user SID. Exception : {0}, StackTrace: {1}.", new object[2] { ex.Message, ex.StackTrace }));
			return null;
		}
		ArrayList arrayList = new ArrayList();
		try
		{
			if (m_UserProfileApplicationProxy != null && (loadAudiences || loadMemberships))
			{
				using SqlCommand sqlCommand = new SqlCommand();
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_GetUserOrgleList);
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				sqlCommand.Parameters.Add("@NTName", SqlDbType.NVarChar, 400).Value = accountName;
				sqlCommand.Parameters.Add("@GetAudiences", SqlDbType.Bit).Value = loadAudiences;
				sqlCommand.Parameters.Add("@GetMemberships", SqlDbType.Bit).Value = loadMemberships;
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (loadAudiences)
				{
					while (sqlDataReader.Read())
					{
						arrayList.Add(new AudienceNameID(sqlDataReader.GetGuid(1), sqlDataReader.GetString(0), isValid: true));
					}
					sqlDataReader.NextResult();
				}
				if (loadMemberships)
				{
					while (sqlDataReader.Read())
					{
						arrayList.Add(new AudienceNameID(sqlDataReader.GetString(1), sqlDataReader.GetString(0), isValid: true));
					}
				}
			}
			if (loadSharePointGroups)
			{
				if (web == null)
				{
					HttpContext current2 = HttpContext.Current;
					if (current2 == null)
					{
						ULS.SendTraceTag(1869313381u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", "GetUserAudienceIDs::GetUserAudienceIDs() cannot resolve SPWeb object for SP Group membership processing. No SharePoint Group IDs will be returned.");
						return arrayList;
					}
					web = SPControl.GetContextWeb(current2);
					if (web == null)
					{
						ULS.SendTraceTag(1869313382u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", "GetUserAudienceIDs::GetUserAudienceIDs() cannot resolve SPWeb object for SP Group membership processing. No SharePoint Group IDs will be returned.");
						return arrayList;
					}
				}
				try
				{
					if (flag)
					{
						SPUser currentUser = web.CurrentUser;
						if (currentUser != null)
						{
							Hashtable hashtable = new Hashtable();
							foreach (SPGroup group in currentUser.Groups)
							{
								arrayList.Add(new AudienceNameID(group, isValid: true));
								hashtable.Add(group.ID, null);
							}
							foreach (SPGroup group2 in web.Groups)
							{
								if (!hashtable.ContainsKey(group2.ID) && group2.ContainsCurrentUser)
								{
									arrayList.Add(new AudienceNameID(group2, isValid: true));
								}
							}
						}
					}
					else
					{
						SPUserCollection siteUsers = web.SiteUsers;
						if (siteUsers != null)
						{
							SPUser sPUser = siteUsers[accountName];
							foreach (SPGroup group3 in sPUser.Groups)
							{
								arrayList.Add(new AudienceNameID(group3, isValid: true));
							}
						}
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1869313383u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "GetUserAudienceIDs::GetUserAudienceIDs() failed in SharePoint Group membership resolution (Exception Message : {0} StackTrace {1} . No SharePoint Group IDs will be returned.", new object[2] { ex2.Message, ex2.StackTrace }));
					return arrayList;
				}
			}
		}
		catch (SqlException ex3)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs22"), new object[2]
			{
				accountName,
				ex3.Number.ToString(NumberFormatInfo.InvariantInfo)
			});
			throw new AudienceNoContentException(text, ex3);
		}
		catch (Exception ex4)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs23"), new object[2] { accountName, ex4.Message });
			throw new AudienceNoContentException(text, ex4);
		}
		finally
		{
			if (text != null)
			{
				ULS.SendTraceTag(1869313384u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", "GetUserAudienceIDs::GetUserAudienceIDs() : " + text);
			}
		}
		return arrayList;
	}

	/// <summary>Counts the number of <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object identifiers in a delimited string and loads the parsed identifiers in string Arrays.</summary>
	/// <returns>An Int32 value that equals the total number of Audience identifiers in the specified string.</returns>
	/// <param name="audienceTextRepresentation">A string containing Audience object identifiers in the format of the Return Value of the GetAudienceIDsAsText method of the <see cref="T:Microsoft.Office.Server.Audience.AudienceManager" /> object.</param>
	/// <param name="globalAudienceIDs">A reference to a string Array for Global Audience types.</param>
	/// <param name="dlDistinguishedNames">A reference to a string Array for Audience objects defined by Distribution Lists.</param>
	/// <param name="sharePointGroupNames"></param>
	public static int GetAudienceIDsFromText(string audienceTextRepresentation, out string[] globalAudienceIDs, out string[] dlDistinguishedNames, out string[] sharePointGroupNames)
	{
		if (audienceTextRepresentation == null)
		{
			throw new ArgumentNullException("audienceTextRepresentation");
		}
		string[] array = Regex.Split(audienceTextRepresentation, ";;");
		if (array.Length > 3)
		{
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("AudiencePickeInvalidTextError"), new object[1] { audienceTextRepresentation }), "audienceTextRepresentation");
		}
		globalAudienceIDs = null;
		dlDistinguishedNames = null;
		sharePointGroupNames = null;
		if (audienceTextRepresentation.Contains(";;"))
		{
			if (array.Length > 0 && array[0].Trim().Length > 0)
			{
				string[] array2 = array[0].Split(',');
				globalAudienceIDs = array2;
			}
			if (array.Length > 1 && array[1].Trim().Length > 0)
			{
				string[] array3 = Regex.Split(array[1], "\n");
				dlDistinguishedNames = array3;
			}
			if (array.Length > 2 && array[2].Trim().Length > 0)
			{
				string[] array4 = array[2].Split(',');
				sharePointGroupNames = array4;
			}
		}
		else if (audienceTextRepresentation.Length > 0)
		{
			string[] array5 = audienceTextRepresentation.Split(new string[2] { "','", "'" }, StringSplitOptions.RemoveEmptyEntries);
			globalAudienceIDs = array5;
		}
		globalAudienceIDs = ((globalAudienceIDs == null) ? new string[0] : globalAudienceIDs);
		dlDistinguishedNames = ((dlDistinguishedNames == null) ? new string[0] : dlDistinguishedNames);
		sharePointGroupNames = ((sharePointGroupNames == null) ? new string[0] : sharePointGroupNames);
		return checked(globalAudienceIDs.Length + dlDistinguishedNames.Length + sharePointGroupNames.Length);
	}

	/// <summary>Creates a delimited text representation of the specified <see cref="T:Microsoft.Office.Server.Audience.Audience" /> objects’ identifiers.</summary>
	/// <returns>Returns a string that contains a text representation of the specified Audience objects. See Remarks for more information.</returns>
	/// <param name="globalAudienceIDs">A string Array containing the GUIDs of Global rule-based <see cref="T:Microsoft.Office.Server.Audience.Audience" /> objects.</param>
	/// <param name="dlDistinguishedNames">A string Array containing the DistinguishedName identifiers of Distribution List based <see cref="T:Microsoft.Office.Server.Audience.Audience" /> objects.
	/// </param>
	/// <param name="sharePointGroupIDs">A string Array containing the GroupIDs of SharePoint Group based <see cref="T:Microsoft.Office.Server.Audience.Audience" /> objects.</param>
	public static string GetAudienceIDsAsText(string[] globalAudienceIDs, string[] dlDistinguishedNames, string[] sharePointGroupIDs)
	{
		if (globalAudienceIDs == null)
		{
			throw new ArgumentNullException("globalAudienceIDs");
		}
		if (dlDistinguishedNames == null)
		{
			throw new ArgumentNullException("dlDistinguishedNames");
		}
		if (sharePointGroupIDs == null)
		{
			throw new ArgumentNullException("sharePointGroupIDs");
		}
		if (checked(globalAudienceIDs.Length + dlDistinguishedNames.Length + sharePointGroupIDs.Length) == 0)
		{
			return string.Empty;
		}
		return GetSelectedAudiencesIDsTextRepresentation(AudienceType.Global, globalAudienceIDs) + ";;" + GetSelectedAudiencesIDsTextRepresentation(AudienceType.DL, dlDistinguishedNames) + ";;" + GetSelectedAudiencesIDsTextRepresentation(AudienceType.SharePointGroup, sharePointGroupIDs);
	}

	private static string GetSelectedAudiencesIDsTextRepresentation(AudienceType targetType, string[] audienceIDs)
	{
		if (!Enum.IsDefined(typeof(AudienceType), targetType))
		{
			throw new InvalidEnumArgumentException(StringResourceManager.GetString("Exception_AudienceManager_cs24"), (int)targetType, typeof(AudienceType));
		}
		if (audienceIDs == null)
		{
			throw new ArgumentNullException("audienceIDs");
		}
		StringBuilder stringBuilder = new StringBuilder();
		if (audienceIDs.Length > 0)
		{
			stringBuilder.Append(audienceIDs[0]);
		}
		string audienceTypeSeparator = GetAudienceTypeSeparator(targetType);
		for (int i = 1; i < audienceIDs.Length; i = checked(i + 1))
		{
			stringBuilder.Append(audienceTypeSeparator);
			stringBuilder.Append(audienceIDs[i]);
		}
		return stringBuilder.ToString();
	}

	private static string GetAudienceTypeSeparator(AudienceType audienceType)
	{
		if (!Enum.IsDefined(typeof(AudienceType), audienceType))
		{
			throw new InvalidEnumArgumentException(StringResourceManager.GetString("Exception_AudienceManager_cs25"), (int)audienceType, typeof(AudienceType));
		}
		switch (audienceType)
		{
		case AudienceType.DL:
			return "\n";
		case AudienceType.Global:
			return ','.ToString();
		case AudienceType.SharePointGroup:
			return ','.ToString();
		default:
			ULS.ShipAssertTag(1869313385u, ULSCat.msoulscat_SPS_UserProfiles, false, "{0}", string.Format(CultureInfo.InvariantCulture, "AudienceManager.GetAudienceTypeSeparator()  Invalid AudienceType: {0}, mising type separator processing logic here.", new object[1] { audienceType }));
			throw new ArgumentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("AudienceInvalidAudienceTypeError"), new object[1] { audienceType }), "audienceType");
		}
	}

	/// <summary>Determines whether a user is a member of a specified audience.</summary>
	/// <returns>true if the specified user is a member of the specified audience; otherwise, false.</returns>
	/// <param name="AccountNameOrg">The account name of the user.</param>
	/// <param name="AudienceGuid">The globally unique identifier of the audience.</param>
	public bool IsMemberOfAudience(string AccountNameOrg, Guid AudienceGuid)
	{
		bool flag = false;
		string text = null;
		if (AccountNameOrg == null)
		{
			throw new AudienceAccountNameNotResolvedException(StringResourceManager.GetString("Exception_AudienceManager_cs26"));
		}
		string text2 = AccountNameOrg.Trim();
		if (text2.Length == 0)
		{
			throw new AudienceAccountNameNotResolvedException(StringResourceManager.GetString("Exception_AudienceManager_cs26"));
		}
		if (object.Equals(AudienceGuid, GUID_AllPortalUser))
		{
			return true;
		}
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_MemberOfAudience);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@NTName", SqlDbType.VarChar, 400).Value = text2;
			sqlCommand.Parameters.Add("@OrgleID", SqlDbType.UniqueIdentifier).Value = AudienceGuid;
			sqlCommand.Parameters.Add("returnVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			if ((int)sqlCommand.Parameters["returnVal"].Value == 1)
			{
				flag = true;
			}
		}
		catch (SqlException ex)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs27"), new object[3]
			{
				AccountNameOrg,
				AudienceGuid.ToString(),
				ex.Number.ToString(NumberFormatInfo.InvariantInfo)
			});
			throw new AudienceExecutionException(text);
		}
		catch (Exception ex2)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs28"), new object[3]
			{
				AccountNameOrg,
				AudienceGuid.ToString(),
				ex2.Message
			});
			throw new AudienceExecutionException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
		AudienceLoader.RegisterAudienceFetchedDuringPageRequest(AudienceGuid, flag);
		return flag;
	}

	/// <summary>Determines whether a user is a member of a specified audience.</summary>
	/// <returns>true if the specified user is a member of the specified audience; otherwise, false. </returns>
	/// <param name="AccountNameOrg">The account name of the user.</param>
	/// <param name="AudienceName">The GUID of the audience.</param>
	public bool IsMemberOfAudience(string AccountNameOrg, string AudienceName)
	{
		if (!m_UserProfileApplicationAvailable)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		bool flag = false;
		string text = null;
		Guid audienceId = Guid.Empty;
		if (AccountNameOrg == null)
		{
			throw new AudienceAccountNameNotResolvedException(StringResourceManager.GetString("Exception_AudienceManager_cs26"));
		}
		if (string.IsNullOrEmpty(AudienceName))
		{
			return false;
		}
		string text2 = AccountNameOrg.Trim();
		if (text2.Length == 0)
		{
			throw new AudienceAccountNameNotResolvedException(StringResourceManager.GetString("Exception_AudienceManager_cs26"));
		}
		if (StringSupport.StringCompareInvariantCulture(AudienceName.Trim(), Microsoft.Office.Server.Audience.AudienceGlobal.AUDIENCENAME_EVERYONE, ignoreCase: true) == 0)
		{
			return true;
		}
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_MemberOfAudienceByName);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@NTName", SqlDbType.VarChar, 400).Value = text2;
			sqlCommand.Parameters.Add("@OrgleName", SqlDbType.VarChar, 200).Value = AudienceName.Trim();
			sqlCommand.Parameters.Add("returnVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				if (sqlDataReader.Read())
				{
					audienceId = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.GetSafeGuid(sqlDataReader["OrgleID"]);
				}
			}
			if ((int)sqlCommand.Parameters["returnVal"].Value == 1)
			{
				flag = true;
			}
		}
		catch (SqlException ex)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs27"), new object[3]
			{
				AccountNameOrg,
				AudienceName,
				ex.Number.ToString(NumberFormatInfo.InvariantInfo)
			});
			throw new AudienceExecutionException(text);
		}
		catch (Exception ex2)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs28"), new object[3] { AccountNameOrg, AudienceName, ex2.Message });
			throw new AudienceExecutionException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
		AudienceLoader.RegisterAudienceFetchedDuringPageRequest(audienceId, flag);
		return flag;
	}

	/// <summary>Gets a list of <see cref="T:Microsoft.Office.Server.Audience.AudienceNameID" /> objects that correspond to the specified list of audience names.</summary>
	/// <returns>System.Collections.ArrayList object that represents a list of <see cref="T:Microsoft.Office.Server.Audience.AudienceNameID" /> objects.</returns>
	/// <param name="AudienceNameList">ArrayList object that contains audience names.</param>
	[Obsolete("Use GetAudience(string AudienceNameOrg) to retrieve Audience.AudienceID instead")]
	public ArrayList GetAudienceIDs(ArrayList AudienceNameList)
	{
		throw new NotImplementedException();
	}

	/// <summary>Gets a list of <see cref="T:Microsoft.Office.Server.Audience.AudienceNameID" /> objects that correspond to the specified list of audience globally unique identifiers (GUIDs).</summary>
	/// <returns>System.Collections.ArrayList object that represents a list of <see cref="T:Microsoft.Office.Server.Audience.AudienceNameID" /> objects.</returns>
	/// <param name="AudienceIDList">ArrayList object that contains audience GUIDs.</param>
	public ArrayList GetAudienceNames(ArrayList AudienceIDList)
	{
		if (!m_UserProfileApplicationAvailable)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		ArrayList arrayList = null;
		string value = null;
		bool flag = true;
		string text = null;
		if (AudienceIDList == null)
		{
			return null;
		}
		int num = 0;
		int num2 = 3500;
		bool flag2 = true;
		checked
		{
			int i;
			do
			{
				text = null;
				StringBuilder stringBuilder = new StringBuilder(30, num2);
				bool flag3 = true;
				for (i = num; i < AudienceIDList.Count; i++)
				{
					string text2;
					try
					{
						if (AudienceIDList[i] != null)
						{
							text2 = ((Guid)AudienceIDList[i]/*cast due to .constrained prefix*/).ToString();
							goto IL_007a;
						}
					}
					catch
					{
					}
					continue;
					IL_007a:
					if (num2 - stringBuilder.Length - text2.Length - 5 <= 0)
					{
						break;
					}
					if (flag3)
					{
						flag3 = false;
					}
					else
					{
						stringBuilder.Append(",");
					}
					stringBuilder.Append("'" + text2 + "'");
				}
				if (AudienceIDList.Count > 0)
				{
					value = stringBuilder.ToString();
					num = i;
				}
				try
				{
					using SqlCommand sqlCommand = new SqlCommand();
					string dbSchema;
					SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_GetOrgleNamesFromIDs);
					sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
					sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
					sqlCommand.Parameters.Add("@AudienceIDs", SqlDbType.VarChar, 7000).Value = value;
					using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
					flag = true;
					while (true)
					{
						if (sqlDataReader.Read())
						{
							if (flag2)
							{
								arrayList = new ArrayList();
								flag2 = false;
							}
							arrayList.Add(new AudienceNameID((Guid)sqlDataReader["OrgleID"], (string)sqlDataReader["OrgleName"], flag));
						}
						else
						{
							if (!sqlDataReader.NextResult())
							{
								break;
							}
							flag = false;
						}
					}
				}
				catch (SqlException ex)
				{
					text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs31"), new object[1] { ex.Number.ToString(NumberFormatInfo.InvariantInfo) });
					throw new AudienceNoContentException(text);
				}
				catch (Exception ex2)
				{
					text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs32"), new object[1] { ex2.Message });
					throw new AudienceNoContentException(text);
				}
				finally
				{
					if (text != null)
					{
						Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
					}
				}
			}
			while (i != AudienceIDList.Count);
			return arrayList;
		}
	}

	/// <summary>Gets an instance of the <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object that represents the audience with the specified name.</summary>
	/// <returns>
	///   <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object that represents the audience with the specified name. Otherwise, null if the audience was not found or cannot be displayed within the current site.</returns>
	/// <param name="AudienceNameOrg">Name of an audience.</param>
	public Audience GetAudience(string AudienceNameOrg)
	{
		if (!m_UserProfileApplicationAvailable)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_UserProfileApplicationProxy);
		if (AudienceNameOrg == null)
		{
			return null;
		}
		string text = Microsoft.Office.Server.Audience.AudienceGlobal.TrimSpace(AudienceNameOrg);
		if (text.Length == 0)
		{
			return null;
		}
		AudienceSiteCollection audienceSites = AudienceSites;
		ArrayList arrayList = audienceSites[SiteURL];
		for (int i = 0; i < arrayList.Count; i = checked(i + 1))
		{
			AudienceCollection audiences = ((AudienceSite)arrayList[i]).Audiences;
			if (audiences.AudienceExist(text))
			{
				return audiences[text];
			}
		}
		return null;
	}

	/// <summary>Gets an instance of the <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object that represents the audience with the specified globally unique identifier (GUID).</summary>
	/// <returns>
	///   <see cref="T:Microsoft.Office.Server.Audience.Audience" /> object that represents the audience with the specified GUID. Otherwise, null if the audience was not found or cannot be displayed within the current site.</returns>
	/// <param name="AudienceID">GUID for an audience.</param>
	public Audience GetAudience(Guid AudienceID)
	{
		if (!m_UserProfileApplicationAvailable)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_UserProfileApplicationProxy);
		AudienceSiteCollection audienceSites = AudienceSites;
		ArrayList arrayList = audienceSites[SiteURL];
		for (int i = 0; i < arrayList.Count; i = checked(i + 1))
		{
			AudienceCollection audiences = ((AudienceSite)arrayList[i]).Audiences;
			if (audiences.AudienceExist(AudienceID))
			{
				return audiences[AudienceID];
			}
		}
		return null;
	}

	internal static int SearchFromGC(string strFilter, string[] rgstrProp, int nTimeout, bool fSortResult, string strSortProp, out ArrayList rgResults)
	{
		return _SearchFromGC(strFilter, rgstrProp, nTimeout, 0, fSortResult, strSortProp, out rgResults);
	}

	internal static int SearchFromGC(string strFilter, string[] rgstrProp, int nTimeout, int nSizeLimit, bool fSortResult, string strSortProp, out ArrayList rgResults)
	{
		return _SearchFromGC(strFilter, rgstrProp, nTimeout, nSizeLimit, fSortResult, strSortProp, out rgResults);
	}

	[PermissionSet(SecurityAction.Assert, Name = "FullTrust")]
	internal static int _SearchFromGC(string strFilter, string[] rgstrProp, int nTimeout, int nSizeLimit, bool fSortResult, string strSortProp, out ArrayList rgResults)
	{
		checked
		{
			if (!Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming))
			{
				rgResults = new ArrayList(20);
				DirectoryEntry directoryEntry = null;
				int result = 0;
				string text = null;
				try
				{
					using (Microsoft.Office.Server.UserProfiles.DS.getRevertedSecurityContextIfUnderWebContext())
					{
						directoryEntry = new DirectoryEntry("GC:");
						if (directoryEntry == null)
						{
							text = StringResourceManager.GetString("Exception_AudienceManager_cs33");
							throw new Win32Exception(8217);
						}
						IEnumerator enumerator = directoryEntry.Children.GetEnumerator();
						if (!enumerator.MoveNext())
						{
							text = StringResourceManager.GetString("Exception_AudienceManager_cs34");
							throw new Win32Exception(8217);
						}
						using DirectorySearcher directorySearcher = new DirectorySearcher((DirectoryEntry)enumerator.Current);
						directorySearcher.Filter = strFilter;
						directorySearcher.PageSize = 10;
						directorySearcher.SearchScope = SearchScope.Subtree;
						if (rgstrProp != null)
						{
							directorySearcher.PropertiesToLoad.AddRange(rgstrProp);
						}
						TimeSpan timeSpan = new TimeSpan(0, 0, nTimeout);
						directorySearcher.ReferralChasing = ReferralChasingOption.None;
						directorySearcher.ServerPageTimeLimit = timeSpan;
						directorySearcher.ServerTimeLimit = timeSpan;
						try
						{
							DateTime now = DateTime.Now;
							SortedList sortedList = null;
							string empty = string.Empty;
							int num = 0;
							using SearchResultCollection searchResultCollection = directorySearcher.FindAll();
							if (fSortResult)
							{
								sortedList = new SortedList(20);
								foreach (SearchResult item in searchResultCollection)
								{
									empty = Microsoft.Office.Server.UserProfiles.DS.GetProp(item.Properties, strSortProp);
									empty = ((empty == null) ? string.Empty : empty);
									sortedList.Add(empty + item.Properties["distinguishedname"][0], item.Properties);
									if ((nSizeLimit > 0 && ++num >= nSizeLimit) || DateTime.Now > now.AddSeconds(nTimeout))
									{
										result = 1;
										break;
									}
								}
								rgResults = new ArrayList(sortedList.Values);
							}
							else
							{
								foreach (SearchResult item2 in searchResultCollection)
								{
									rgResults.Add(item2.Properties);
									if ((nSizeLimit > 0 && ++num >= nSizeLimit) || DateTime.Now > now.AddSeconds(nTimeout))
									{
										result = 1;
										break;
									}
								}
							}
						}
						catch (Exception ex)
						{
							text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs35"), new object[1] { ex.Message });
							throw new ApplicationException(StringResourceManager.GetString("Exception_AudienceManager_cs36"), ex);
						}
					}
				}
				catch (Exception ex2)
				{
					if (text == null)
					{
						text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs37"), new object[1] { ex2.Message });
					}
					throw;
				}
				finally
				{
					directoryEntry?.Dispose();
					if (text != null)
					{
						text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs38"), new object[2] { text, strFilter });
						Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
					}
				}
				return result;
			}
			string text2 = null;
			try
			{
				using (Microsoft.Office.Server.UserProfiles.DS.getRevertedSecurityContextIfUnderWebContext())
				{
					using DirectoryEntry directoryEntry2 = new DirectoryEntry("GC:");
					IEnumerator enumerator4 = directoryEntry2.Children.GetEnumerator();
					if (!enumerator4.MoveNext())
					{
						text2 = StringResourceManager.GetString("Exception_AudienceManager_cs34");
						throw new Win32Exception(8217);
					}
					using DirectoryEntry searchRoot = (DirectoryEntry)enumerator4.Current;
					try
					{
						IList<ResultPropertyCollection> foundEntities;
						bool flag = Microsoft.Office.Server.UserProfiles.DS.SearchAD(searchRoot, strFilter, rgstrProp, TimeSpan.FromSeconds(nTimeout), nSizeLimit, fSortResult, strSortProp, out foundEntities);
						rgResults = new ArrayList(foundEntities.Count);
						foreach (ResultPropertyCollection item3 in foundEntities)
						{
							rgResults.Add(item3);
						}
						return (!flag) ? 1 : 0;
					}
					catch (Exception ex3)
					{
						text2 = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs35"), new object[1] { ex3.Message });
						throw new ApplicationException(StringResourceManager.GetString("Exception_AudienceManager_cs36"), ex3);
					}
				}
			}
			catch (Exception ex4)
			{
				if (text2 == null)
				{
					text2 = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs37"), new object[1] { ex4.Message });
				}
				throw;
			}
			finally
			{
				if (text2 != null)
				{
					text2 = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_AudienceManager_cs38"), new object[2] { text2, strFilter });
					Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text2, null);
				}
			}
		}
	}

	public Audience[] Search(string searchPattern)
	{
		if (searchPattern == null)
		{
			throw new ArgumentNullException("searchPattern");
		}
		return Search(new string[1] { searchPattern });
	}

	public Audience[] Search(string[] searchPattern)
	{
		if (!m_UserProfileApplicationAvailable)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		List<Audience> list = new List<Audience>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.Audience_Search);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@Term1", SqlDbType.NVarChar, 255).Value = searchPattern[0];
			if (searchPattern.Length > 1)
			{
				sqlCommand.Parameters.Add("@Term2", SqlDbType.NVarChar, 255).Value = searchPattern[1];
			}
			if (searchPattern.Length > 2)
			{
				sqlCommand.Parameters.Add("@Term3", SqlDbType.NVarChar, 255).Value = searchPattern[2];
			}
			if (searchPattern.Length > 3)
			{
				sqlCommand.Parameters.Add("@Term4", SqlDbType.NVarChar, 255).Value = searchPattern[3];
			}
			if (searchPattern.Length > 4)
			{
				sqlCommand.Parameters.Add("@Term5", SqlDbType.NVarChar, 255).Value = searchPattern[4];
			}
			if (searchPattern.Length > 5)
			{
				sqlCommand.Parameters.Add("@Term6", SqlDbType.NVarChar, 255).Value = searchPattern[5];
			}
			if (searchPattern.Length > 6)
			{
				sqlCommand.Parameters.Add("@Term7", SqlDbType.NVarChar, 255).Value = searchPattern[6];
			}
			if (searchPattern.Length > 7)
			{
				sqlCommand.Parameters.Add("@Term8", SqlDbType.NVarChar, 255).Value = searchPattern[7];
			}
			if (searchPattern.Length > 8)
			{
				sqlCommand.Parameters.Add("@Term9", SqlDbType.NVarChar, 255).Value = searchPattern[8];
			}
			if (searchPattern.Length > 9)
			{
				sqlCommand.Parameters.Add("@Term10", SqlDbType.NVarChar, 255).Value = searchPattern[9];
			}
			if (searchPattern.Length > 10)
			{
				throw new TooManySearchTermException();
			}
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader != null)
				{
					while (sqlDataReader.Read())
					{
						Audience audience = GetAudience((Guid)sqlDataReader["AudienceID"]);
						list.Add(audience);
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(963273065u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileSearchManager.SearchAudiences() Exception: {0}", ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs25"));
			}
		}
		return list.ToArray();
	}

	public Audience[] Resolve(string searchPattern)
	{
		if (!m_UserProfileApplicationAvailable)
		{
			throw new UserProfileException(StringResourceManager.GetString("Exception_AudienceManager_cs46"));
		}
		List<Audience> list = new List<Audience>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.Audience_Resolve);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@Term1", SqlDbType.NVarChar, 255).Value = searchPattern;
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader != null)
				{
					while (sqlDataReader.Read())
					{
						Audience audience = GetAudience((Guid)sqlDataReader["AudienceID"]);
						list.Add(audience);
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(964196986u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileManager.ResolveProfile Exception: {0}", ex);
				throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs26"));
			}
		}
		return list.ToArray();
	}

	/// <param name="audienceTextRepresentation">..</param>
	/// <param name="showUntargetedAudience">..</param>
	public static bool IsCurrentUserInAudienceOf(string audienceTextRepresentation, bool showUntargetedAudience)
	{
		try
		{
			if (null == SPServiceContext.Current || !Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
			{
				return true;
			}
			AudienceLoader audienceLoader = AudienceLoader.GetAudienceLoader();
			return IsCurrentUserInAudienceOf(audienceLoader, audienceTextRepresentation, showUntargetedAudience);
		}
		catch (Exception ex)
		{
			string text = ((HttpContext.Current != null) ? SPAlternateUrl.ContextUri.AbsoluteUri : "(unknown)");
			ULS.SendExceptionTag(1869313386u, ULSCat.msoulscat_SPS_UserProfiles, ex, "AudienceLoader.IsCurrentUserInAudienceOf() throws exception, assumes the user is not in the requested audience (URL='" + text + "', Audiences='" + audienceTextRepresentation + "').");
		}
		return false;
	}

	/// <param name="audienceLoader">..</param>
	/// <param name="audienceTextRepresentation">..</param>
	/// <param name="showUntargetedAudience">..</param>
	public static bool IsCurrentUserInAudienceOf(AudienceLoader audienceLoader, string audienceTextRepresentation, bool showUntargetedAudience)
	{
		if (audienceLoader == null)
		{
			throw new ArgumentNullException("audienceLoader");
		}
		if (null == SPServiceContext.Current || !Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
		{
			return true;
		}
		bool result = false;
		try
		{
			if (audienceTextRepresentation == null || audienceTextRepresentation.Length == 0)
			{
				return showUntargetedAudience ? true : false;
			}
			string[] globalAudienceIDs = null;
			string[] dlDistinguishedNames = null;
			string[] sharePointGroupNames = null;
			int audienceIDsFromText = GetAudienceIDsFromText(audienceTextRepresentation, out globalAudienceIDs, out dlDistinguishedNames, out sharePointGroupNames);
			audienceLoader.EnsureCurrentUserAudienceIDs(needAudienceName: false, globalAudienceIDs.Length > 0, dlDistinguishedNames.Length > 0, sharePointGroupNames.Length > 0);
			if (audienceIDsFromText == 0)
			{
				return showUntargetedAudience ? true : false;
			}
			string[] array = globalAudienceIDs;
			foreach (string text in array)
			{
				bool flag = audienceLoader.IsUserMemberOfGlobalAudience(text);
				AudienceLoader.RegisterAudienceFetchedDuringPageRequest(new Guid(text), flag);
				if (flag)
				{
					result = true;
				}
			}
			string[] array2 = dlDistinguishedNames;
			foreach (string text2 in array2)
			{
				bool flag2 = audienceLoader.IsUserMemberOfDL(text2);
				AudienceLoader.RegisterAudienceFetchedDuringPageRequest(text2, flag2);
				if (flag2)
				{
					result = true;
				}
			}
			string[] array3 = sharePointGroupNames;
			foreach (string text3 in array3)
			{
				bool flag3 = audienceLoader.IsUserMemberOfSharePointGroup(text3);
				AudienceLoader.RegisterSharePointGroupFetchedDuringPageRequest(text3, flag3);
				if (flag3)
				{
					result = true;
				}
			}
		}
		catch (Exception ex)
		{
			string text4 = ((HttpContext.Current != null) ? SPAlternateUrl.ContextUri.AbsoluteUri : "(unknown)");
			ULS.SendExceptionTag(1869313396u, ULSCat.msoulscat_SPS_UserProfiles, ex, "AudienceLoader.IsCurrentUserInAudienceOf() throws exception, assumes the user is not in the requested audience (URL='" + text4 + "', Audiences='" + audienceTextRepresentation + "').");
		}
		return result;
	}

	/// <summary>Checks whether the audience membership of the current user is contained in the audience list of any Web Parts in this Web site based on Microsoft Windows SharePoint Services.</summary>
	/// <returns>A Boolean value. true if the audience list contained in the isIncludedFilter parameter is persisted by a Web Part in this SharePoint site; otherwise, false. </returns>
	/// <param name="isIncludedFilter">List of audience globally unique identifiers (GUIDs) in comma-delimited format. Each GUID must be contained in single quotation marks.</param>
	public bool CheckRuntimeRender(string isIncludedFilter)
	{
		return IsCurrentUserInAudienceOf(isIncludedFilter, showUntargetedAudience: true);
	}

	/// <summary>Verifies the validity of the specified string of globally unique identifiers (GUID)s for an audience.</summary>
	/// <returns>String that is a substring of the <paramref name="PersistedString" /> parameter that contains a comma-delimited list of valid GUIDs.</returns>
	/// <param name="PersistedString">String of comma-delimited GUIDs for an audience.</param>
	public string ValidateIsIncludedFilter(string PersistedString)
	{
		return PersistedString;
	}

	/// <summary>Initializes an array of strings that are used by the audience Web Part.</summary>
	/// <returns>System.Collections.ArrayList object that contains strings used by the audience Web Part. </returns>
	/// <param name="ci">Instance of a CultureInfo object that specifies the culture and other globalization information.</param>
	public ArrayList InitializeStrings(CultureInfo ci)
	{
		ArrayList arrayList = new ArrayList();
		arrayList.Add(StringResourceManager.GetString("ProfileDBLoc_AudienceError_TargetAudiences"));
		return arrayList;
	}

	/// <summary>Determines if the current ServerContext and UserProfileApplication have been set.</summary>
	/// <returns>True if the context and user values have been set; otherwise, false.</returns>
	public bool IsFilterActive()
	{
		if (SPServiceContext.Current != null && Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
		{
			return true;
		}
		return false;
	}

	/// <summary>Requests an IToolPaneControl interface.</summary>
	/// <returns>An IToolPaneControl interface.</returns>
	public IToolPaneControl GetToolPaneControl()
	{
		if (SPServiceContext.Current != null && Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IsAvailable(SPServiceContext.Current))
		{
			AudienceEditor audienceEditor = new AudienceEditor();
			audienceEditor.Types = AudienceEditor.AudienceType.GlobalAudience | AudienceEditor.AudienceType.DL | AudienceEditor.AudienceType.SharePointGroup;
			audienceEditor.MultiSelect = true;
			audienceEditor.AllowTypeIn = true;
			return audienceEditor;
		}
		return new EmptyToolPaneControl();
	}
}
