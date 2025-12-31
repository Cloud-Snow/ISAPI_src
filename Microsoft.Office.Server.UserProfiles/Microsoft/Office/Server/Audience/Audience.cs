using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents an audience on a SharePoint Server 2010 site. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class Audience
{
	private AudienceManager m_AudienceManager;

	private Microsoft.Office.Server.Audience.AudienceInfo m_AudienceInfo;

	private AudienceSiteInfo m_AudienceSiteInfo;

	private ArrayList m_AudienceRulesList;

	private ArrayList m_MembershipList;

	private bool m_bAudienceRuleLoad;

	private bool m_AudienceInfoChanged;

	private bool m_AudienceRuleChanged;

	private bool m_AudienceMemberChanged;

	private bool m_AuidenceGroupOperationChanged;

	private bool m_bInCompilation;

	private Guid PartitionID => m_AudienceManager.PartitionID;

	/// <summary>Gets the GUID for this audience.</summary>
	/// <returns>An object that represents the GUID for this audience.</returns>
	public Guid AudienceID => m_AudienceInfo.AudienceID;

	/// <summary>Gets or sets the name of this audience.</summary>
	/// <returns>A string that represents the name of this audience.</returns>
	public string AudienceName
	{
		get
		{
			return m_AudienceInfo.AudienceName;
		}
		set
		{
			_CheckDefaultAudience();
			Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_AudienceSiteInfo.UserProfileApplicationProxy);
			string audienceName = Microsoft.Office.Server.Audience.AudienceGlobal.VerifyAudienceName(value);
			m_AudienceInfo.AudienceName = audienceName;
			m_AudienceInfoChanged = true;
		}
	}

	/// <summary>Gets or sets the description for this audience.</summary>
	/// <returns>A string containing a description for this audience.</returns>
	public string AudienceDescription
	{
		get
		{
			return m_AudienceInfo.AudienceDescription;
		}
		set
		{
			_CheckDefaultAudience();
			Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_AudienceSiteInfo.UserProfileApplicationProxy);
			string audienceDescription = Microsoft.Office.Server.Audience.AudienceGlobal.VerifyAudienceDescription(value);
			m_AudienceInfo.AudienceDescription = audienceDescription;
			m_AudienceInfoChanged = true;
		}
	}

	/// <summary>Gets or sets the owner account name for this audience.</summary>
	/// <returns>A string that represents the owner account name for this audience.</returns>
	public string OwnerAccountName
	{
		get
		{
			return m_AudienceInfo.OwnerAccountName;
		}
		set
		{
			_CheckDefaultAudience();
			Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_AudienceSiteInfo.UserProfileApplicationProxy);
			m_AudienceInfo.OwnerAccountName = Microsoft.Office.Server.Audience.AudienceGlobal.VerifyOwnerAccountName(value);
			m_AudienceInfoChanged = true;
		}
	}

	/// <summary>Gets or sets a member of the <see cref="T:Microsoft.Office.Server.Audience.AudienceGroupOperation" /> enumeration that indicates the group operation that applies to this audience.</summary>
	/// <returns>An enumeration that indicates the group operation that applies to this audience.</returns>
	public AudienceGroupOperation GroupOperation
	{
		get
		{
			return m_AudienceInfo.GroupOperation;
		}
		set
		{
			if (m_AudienceInfo.GroupOperation == value)
			{
				return;
			}
			if (m_AudienceInfo.GroupOperation != AudienceGroupOperation.AUDIENCE_MIX_OPERATION)
			{
				switch (value)
				{
				case AudienceGroupOperation.AUDIENCE_MIX_OPERATION:
					break;
				default:
					throw new AudienceGroupOperationException(StringResourceManager.GetString("Exception_Audience_cs8"));
				case AudienceGroupOperation.AUDIENCE_OR_OPERATION:
				case AudienceGroupOperation.AUDIENCE_AND_OPERATION:
					m_AudienceInfo.NewGroupOperation = value;
					m_AuidenceGroupOperationChanged = true;
					return;
				}
			}
			throw new AudienceGroupOperationException(StringResourceManager.GetString("Exception_Audience_cs7"));
		}
	}

	/// <summary>Gets the date when the rules for this audience were last updated.</summary>
	/// <returns>A value that represents the date when the rules for this audience were last updated.</returns>
	public DateTime LastRuleUpdate
	{
		get
		{
			if (m_AudienceMemberChanged)
			{
				_LoadAudienceMemberShip();
			}
			return m_AudienceInfo.LastRuleUpdate;
		}
	}

	/// <summary>Gets the date when the audience properties were last changed.</summary>
	/// <returns>A value representing when the audience properties were last changed.</returns>
	public DateTime LastPropertyUpdate
	{
		get
		{
			if (m_AudienceMemberChanged)
			{
				_LoadAudienceMemberShip();
			}
			return m_AudienceInfo.LastPropertyUpdate;
		}
	}

	/// <summary>Gets the date when this audience was created.</summary>
	/// <returns>A value that represents when the audience was created.</returns>
	public DateTime CreateTime
	{
		get
		{
			if (m_AudienceMemberChanged)
			{
				_LoadAudienceMemberShip();
			}
			return m_AudienceInfo.CreateTime;
		}
	}

	/// <summary>Gets the date when the rules for this audience were last compiled.</summary>
	/// <returns>A value that represents the date when rules for this audience were last compiled.</returns>
	public DateTime LastCompilation
	{
		get
		{
			if (m_AudienceMemberChanged)
			{
				_LoadAudienceMemberShip();
			}
			return m_AudienceInfo.LastCompilation;
		}
	}

	/// <summary>Gets last error message that occurred during rule compilation.</summary>
	/// <returns>A string that represents the last error message that occurred during rule compilation.</returns>
	public string LastError
	{
		get
		{
			if (m_AudienceMemberChanged)
			{
				_LoadAudienceMemberShip();
			}
			return m_AudienceInfo.LastError;
		}
	}

	/// <summary>Gets the membership count for this audience.</summary>
	/// <returns>A 32-bit integer that contains the membership count for this audience.</returns>
	public int MemberShipCount
	{
		get
		{
			if (m_AudienceMemberChanged || m_bInCompilation)
			{
				_LoadAudienceMemberShip();
			}
			if (m_bInCompilation)
			{
				throw new AudienceInCompilationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs9"), new object[1] { m_AudienceInfo.AudienceName }));
			}
			return m_AudienceInfo.MemberShipCount;
		}
	}

	/// <summary>Gets the URL for the portal site associated with this audience.</summary>
	/// <returns>A string that represents the site URL for this audience.</returns>
	[Obsolete("AudienceSite property is obsolete")]
	public string AudienceSite => m_AudienceSiteInfo.SiteURL;

	/// <summary>Gets or sets an array of <see cref="T:Microsoft.Office.Server.Audience.AudienceRuleComponent" /> objects that represents rules that define this audience.</summary>
	/// <returns>An ArrayList object that contains a list of rules that define this audience. Each item in the list contains the rule operand, operator, and value.</returns>
	public ArrayList AudienceRules
	{
		get
		{
			if (!m_bAudienceRuleLoad)
			{
				_LoadAudienceRules();
			}
			return m_AudienceRulesList;
		}
		set
		{
			_CheckDefaultAudience();
			Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_AudienceSiteInfo.UserProfileApplicationProxy);
			if (value != null)
			{
				m_AudienceRulesList = new ArrayList(value);
				m_AudienceRuleChanged = true;
			}
		}
	}

	internal Audience(AudienceManager Manager, Microsoft.Office.Server.Audience.AudienceInfo AudienceInfo, AudienceSiteInfo AudienceSiteInfo)
	{
		m_AudienceManager = Manager;
		m_AudienceInfo = AudienceInfo;
		if (StringSupport.StringCompareInvariantCulture(m_AudienceInfo.AudienceName, Microsoft.Office.Server.Audience.AudienceGlobal.AUDIENCENAME_EVERYONE, ignoreCase: true) == 0)
		{
			m_AudienceSiteInfo = new AudienceSiteInfo(AudienceSiteInfo.UserProfileApplicationProxy, AudienceAccessRights.AUDIENCE_READONLY);
		}
		else
		{
			m_AudienceSiteInfo = AudienceSiteInfo;
		}
		m_AudienceMemberChanged = true;
		m_AuidenceGroupOperationChanged = false;
		m_bInCompilation = false;
	}

	private void _CheckDefaultAudience()
	{
		if (StringSupport.StringCompareInvariantCulture(AudienceName, Microsoft.Office.Server.Audience.AudienceGlobal.AUDIENCENAME_EVERYONE, ignoreCase: true) == 0)
		{
			throw new UnauthorizedAccessException(StringResourceManager.GetString("Exception_Audience_cs0"));
		}
	}

	private void _LoadAudienceRules()
	{
		string text = null;
		CultureInfo currentSiteCulture = ServerApplication.CurrentSiteCulture;
		Hashtable audienceOperatorHashList = m_AudienceManager.GetAudienceOperatorHashList();
		Hashtable audienceLeftContentHashList = m_AudienceManager.GetAudienceLeftContentHashList();
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_GetOrgleRules);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@OrgleName", SqlDbType.NVarChar, 200).Value = m_AudienceInfo.AudienceName;
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			bool flag = true;
			while (sqlDataReader.Read())
			{
				if (flag)
				{
					m_AudienceRulesList = new ArrayList();
					flag = false;
				}
				string text2 = ((sqlDataReader["PropertyName"] != DBNull.Value) ? ((string)sqlDataReader["PropertyName"]) : ((sqlDataReader["LeftContent"] != DBNull.Value) ? ((string)sqlDataReader["LeftContent"]) : null));
				string PropertyValue = ((sqlDataReader["RightContent"] != DBNull.Value) ? ((string)sqlDataReader["RightContent"]) : null);
				AudienceOperator audienceOperator = null;
				audienceOperator = (AudienceOperator)audienceOperatorHashList[(string)sqlDataReader["OrgleOpName"]];
				if (!audienceOperator.bGroupOperator)
				{
					AudienceLeftContent audienceLeftContent = null;
					audienceLeftContent = (AudienceLeftContent)audienceLeftContentHashList[text2];
					m_AudienceManager.ConvertPropertyVal(audienceLeftContent, text2, CultureInfo.InvariantCulture, currentSiteCulture, ref PropertyValue);
				}
				m_AudienceRulesList.Add(new AudienceRuleComponent(text2, (string)sqlDataReader["OrgleOpName"], PropertyValue));
			}
		}
		catch (SqlException ex)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs1"), new object[2]
			{
				m_AudienceInfo.AudienceName,
				ex.Number.ToString(NumberFormatInfo.InvariantInfo)
			});
			throw new AudienceExecutionException(text);
		}
		catch (Exception ex2)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs2"), new object[2] { m_AudienceInfo.AudienceName, ex2.Message });
			throw new AudienceExecutionException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
		m_bAudienceRuleLoad = true;
	}

	private void _LoadAudienceMemberShip()
	{
		string text = null;
		string text2 = null;
		string text3 = null;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_GetOrgleMembers);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@OrgleName", SqlDbType.NVarChar, 200).Value = m_AudienceInfo.AudienceName;
			sqlCommand.Parameters.Add("@Collation", SqlDbType.NVarChar, 60).Value = Microsoft.Office.Server.Audience.AudienceGlobal.GetCollation(m_AudienceSiteInfo.UserProfileApplicationProxy);
			sqlCommand.Parameters.Add("returnVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				bool flag = true;
				while (sqlDataReader.Read())
				{
					if (flag)
					{
						m_MembershipList = new ArrayList();
						flag = false;
					}
					text2 = ((sqlDataReader["PreferredName"] == DBNull.Value) ? null : ((string)sqlDataReader["PreferredName"]));
					text3 = ((sqlDataReader["Email"] == DBNull.Value) ? null : ((string)sqlDataReader["Email"]));
					m_MembershipList.Add(new UserInfo((Guid)sqlDataReader["UserID"], (string)sqlDataReader["AccountName"], text2, text3));
				}
			}
			m_bInCompilation = (int)sqlCommand.Parameters["returnVal"].Value == 1;
		}
		catch (SqlException ex)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs3"), new object[2]
			{
				m_AudienceInfo.AudienceName,
				ex.Number.ToString(NumberFormatInfo.InvariantInfo)
			});
			throw new AudienceExecutionException(text);
		}
		catch (Exception ex2)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs4"), new object[2] { m_AudienceInfo.AudienceName, ex2.Message });
			throw new AudienceExecutionException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
		text = null;
		m_AudienceMemberChanged = false;
		try
		{
			string ownerAccountName = string.Empty;
			using SqlCommand sqlCommand2 = new SqlCommand();
			string dbSchema2;
			SqlSession profileDatabaseSqlSession2 = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema2);
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.SetCommandText(dbSchema2, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_GetOrgleDetail);
			sqlCommand2.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand2.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand2.Parameters.Add("@OrgleID", SqlDbType.UniqueIdentifier).Value = m_AudienceInfo.AudienceID;
			using SqlDataReader sqlDataReader2 = profileDatabaseSqlSession2.ExecuteReader(sqlCommand2);
			AudienceGroupOperation groupOperation = AudienceGroupOperation.AUDIENCE_NOGROUP_OPERATION;
			DateTime lastRuleUpdate = new DateTime(0L);
			DateTime lastCompilation = new DateTime(0L);
			DateTime lastPropertyUpdate = new DateTime(0L);
			DateTime createTime = new DateTime(0L);
			int memberShipCount = 0;
			while (sqlDataReader2.Read())
			{
				if (sqlDataReader2["GroupType"] != DBNull.Value)
				{
					groupOperation = (AudienceGroupOperation)(short)sqlDataReader2["GroupType"];
				}
				if (sqlDataReader2["LastRuleUpdate"] != DBNull.Value)
				{
					lastRuleUpdate = (DateTime)sqlDataReader2["LastRuleUpdate"];
				}
				if (sqlDataReader2["LastPropertyUpdate"] != DBNull.Value)
				{
					lastPropertyUpdate = (DateTime)sqlDataReader2["LastPropertyUpdate"];
				}
				if (sqlDataReader2["CreateTime"] != DBNull.Value)
				{
					createTime = (DateTime)sqlDataReader2["CreateTime"];
				}
				if (sqlDataReader2["LastUpdate"] != DBNull.Value)
				{
					lastCompilation = (DateTime)sqlDataReader2["LastUpdate"];
				}
				if (sqlDataReader2["MembershipCount"] != DBNull.Value)
				{
					memberShipCount = (int)sqlDataReader2["MembershipCount"];
				}
				if (sqlDataReader2["OwnerAccountName"] != DBNull.Value)
				{
					ownerAccountName = (string)sqlDataReader2["OwnerAccountName"];
				}
				m_AudienceInfo.Update((string)sqlDataReader2["OrgleName"], (string)sqlDataReader2["OrgleNameDescription"], ownerAccountName, groupOperation, lastRuleUpdate, lastCompilation, memberShipCount, lastPropertyUpdate, createTime);
			}
		}
		catch (SqlException ex3)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs5"), new object[2]
			{
				m_AudienceInfo.AudienceName,
				ex3.Number.ToString(NumberFormatInfo.InvariantInfo)
			});
			throw new AudienceExecutionException(text);
		}
		catch (Exception ex4)
		{
			text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs6"), new object[2] { m_AudienceInfo.AudienceName, ex4.Message });
			throw new AudienceExecutionException(text);
		}
		finally
		{
			if (text != null)
			{
				Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
			}
		}
	}

	/// <summary>Determines whether a user is a member of this audience.</summary>
	/// <returns>true if the user is a member; otherwise, false.</returns>
	/// <param name="AccountNameOrg">The account name of the user.</param>
	public bool IsMember(string AccountNameOrg)
	{
		return m_AudienceManager.IsMemberOfAudience(AccountNameOrg, AudienceID);
	}

	/// <summary>Saves all changes to audience data in the database, such as updated name, description, and operator list.</summary>
	public void Commit()
	{
		SPUtility.ValidateFormDigest();
		int num = 0;
		string text = null;
		string text2 = null;
		Microsoft.Office.Server.Audience.AudienceGlobal.CanAccess(m_AudienceSiteInfo.UserProfileApplicationProxy);
		checked
		{
			if (m_AudienceInfoChanged || m_AuidenceGroupOperationChanged)
			{
				if (m_AuidenceGroupOperationChanged)
				{
					ArrayList audienceRules = AudienceRules;
					if (audienceRules != null)
					{
						for (int i = 0; i < audienceRules.Count; i++)
						{
							AudienceRuleComponent audienceRuleComponent = (AudienceRuleComponent)audienceRules[i];
							if (audienceRuleComponent.LeftContent == null)
							{
								if (m_AudienceInfo.NewGroupOperation == AudienceGroupOperation.AUDIENCE_OR_OPERATION)
								{
									audienceRuleComponent.Operator = Microsoft.Office.Server.Audience.AudienceGlobal.GROUPOPERATOR_OR_DISPLAY;
								}
								else
								{
									audienceRuleComponent.Operator = Microsoft.Office.Server.Audience.AudienceGlobal.GROUPOPERATOR_AND_DISPLAY;
								}
							}
						}
						AudienceRules = audienceRules;
					}
				}
				try
				{
					using SqlCommand sqlCommand = new SqlCommand();
					string dbSchema;
					SqlSession profileDatabaseSqlSession = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_UpdateOrgleName);
					sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
					sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
					sqlCommand.Parameters.Add("@OrgleID", SqlDbType.UniqueIdentifier).Value = m_AudienceInfo.AudienceID;
					sqlCommand.Parameters.Add("@OrgleName", SqlDbType.NVarChar, 200).Value = m_AudienceInfo.AudienceName;
					sqlCommand.Parameters.Add("@OrgleDescription", SqlDbType.NVarChar, 1500).Value = m_AudienceInfo.AudienceDescription;
					sqlCommand.Parameters.Add("@OwnerAccountName", SqlDbType.NVarChar, 400).Value = m_AudienceInfo.OwnerAccountName;
					sqlCommand.Parameters.Add("@GroupType", SqlDbType.SmallInt).Value = m_AudienceInfo.NewGroupOperation;
					using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
					while (sqlDataReader.Read())
					{
						switch ((int)sqlDataReader["Error"])
						{
						case 1:
							text2 = m_AudienceInfo.AudienceName + " can't be found in system, thus Commit for updating the Audience failed.";
							throw new AudienceExecutionException(text2);
						case 2:
							text2 = "Audience Name must be unique in system, your new name " + m_AudienceInfo.AudienceName + " for original Audience " + m_AudienceInfo.AudienceName + " already exists.";
							throw new AudienceDuplicateNameException(text2);
						}
					}
				}
				catch (AudienceExecutionException)
				{
					throw;
				}
				catch (AudienceDuplicateNameException)
				{
					throw;
				}
				catch (SqlException ex3)
				{
					ULS.SendTraceTag(1647458165u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Audience.Commit() SQL Exception (Name = '{0}'): {1}.", m_AudienceInfo.AudienceName, ex3);
					text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs10"), new object[2]
					{
						m_AudienceInfo.AudienceName,
						ex3.Number.ToString(NumberFormatInfo.InvariantInfo)
					});
					throw new AudienceExecutionException(text);
				}
				catch (Exception ex4)
				{
					ULS.SendTraceTag(1647458166u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Audience.Commit() Exception (Name = '{0}'): {1}.", m_AudienceInfo.AudienceName, ex4);
					text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs11"), new object[2] { m_AudienceInfo.AudienceName, ex4.Message });
					throw new AudienceExecutionException(text);
				}
				finally
				{
					if (text != null)
					{
						Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
					}
					if (text2 != null)
					{
						Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceOM : " + text2, null);
					}
				}
				m_AudienceInfoChanged = false;
			}
			if (m_AudienceRuleChanged)
			{
				string text3 = "";
				bool flag = false;
				bool bReload = true;
				bool flag2 = false;
				int num2 = 0;
				int num3 = 0;
				bool flag3 = false;
				string text4 = null;
				int num4 = 0;
				int num5 = 0;
				Hashtable audienceOperatorHashList = m_AudienceManager.GetAudienceOperatorHashList();
				Hashtable audienceLeftContentHashList = m_AudienceManager.GetAudienceLeftContentHashList();
				int count = m_AudienceRulesList.Count;
				StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
				XmlTextWriter xmlTextWriter = new XmlTextWriter(stringWriter);
				xmlTextWriter.WriteStartDocument();
				xmlTextWriter.WriteStartElement("MSORGLE");
				xmlTextWriter.WriteStartElement("ORGLE");
				xmlTextWriter.WriteAttributeString("OrgleName", m_AudienceInfo.AudienceName);
				for (int j = 0; j < count; j++)
				{
					string leftContent = ((AudienceRuleComponent)m_AudienceRulesList[j]).LeftContent;
					bool flag4 = ((StringSupport.StringCompareInvariantCulture(Microsoft.Office.Server.Audience.AudienceGlobal.DL, leftContent, ignoreCase: true) != 0 && StringSupport.StringCompareInvariantCulture(Microsoft.Office.Server.Audience.AudienceGlobal.EVERYONEUNDER, leftContent, ignoreCase: true) != 0) ? true : false);
					string key = ((AudienceRuleComponent)m_AudienceRulesList[j]).Operator;
					text3 = null;
					bool flag5 = false;
					flag = false;
					AudienceOperator audienceOperator = (AudienceOperator)audienceOperatorHashList[key];
					if (audienceOperator == null)
					{
						throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs12"), new object[1] { m_AudienceInfo.AudienceName }));
					}
					text3 = audienceOperator.Operator;
					flag5 = audienceOperator.bNotOperator;
					flag = audienceOperator.bGroupOperator;
					AudienceLeftContent audienceLeftContent = null;
					string PropertyValue = null;
					if (!flag)
					{
						num4++;
						if (num4 > Microsoft.Office.Server.Audience.AudienceGlobal.MAX_AUDIENCERULECOMPONENTS)
						{
							throw new AudienceRuleRightContentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs13"), new object[1] { m_AudienceInfo.AudienceName }));
						}
						flag2 = false;
						AudienceLeftContent audienceLeftContent2 = null;
						audienceLeftContent2 = (AudienceLeftContent)audienceLeftContentHashList[leftContent];
						if (audienceLeftContent2 == null)
						{
							throw new AudienceRuleLeftContentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs14"), new object[1] { leftContent }));
						}
						if (text3 == "=" && !flag5 && audienceLeftContent2.IsPerson)
						{
							flag2 = true;
						}
						PropertyValue = ((AudienceRuleComponent)m_AudienceRulesList[j]).RightContent;
						if (flag4 && !flag)
						{
							audienceLeftContent = m_AudienceManager.CheckPropertyVal(audienceLeftContent2, leftContent, ref PropertyValue, bReload, flag2);
							bReload = false;
						}
						if (StringSupport.StringCompareInvariantCulture(text3, Microsoft.Office.Server.Audience.AudienceGlobal.EVERYONEUNDER_OPERATOR, ignoreCase: true) == 0 && StringSupport.StringCompareInvariantCulture(leftContent, Microsoft.Office.Server.Audience.AudienceGlobal.EVERYONEUNDER, ignoreCase: true) == 0)
						{
							audienceLeftContent = m_AudienceManager.CheckPropertyVal(audienceLeftContent2, leftContent, ref PropertyValue, bReload, bCheckAccountFormat: true);
						}
					}
					if (text3 == null)
					{
						throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs12"), new object[1] { m_AudienceInfo.AudienceName }));
					}
					if (PropertyValue == null && !flag)
					{
						throw new AudienceRuleRightContentException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs15"), new object[1] { m_AudienceInfo.AudienceName }));
					}
					if (flag)
					{
						if ("(" == text3)
						{
							if (j != 0 && !flag3)
							{
								throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs16"), new object[2]
								{
									m_AudienceInfo.AudienceName,
									(j + 1).ToString(NumberFormatInfo.CurrentInfo)
								}));
							}
							if (flag3 && ")" == text4)
							{
								throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs16"), new object[2]
								{
									m_AudienceInfo.AudienceName,
									(j + 1).ToString(NumberFormatInfo.CurrentInfo)
								}));
							}
							num2++;
							num5++;
							if (num5 > Microsoft.Office.Server.Audience.AudienceGlobal.MAX_AUDIENCERULENESTLEVELS)
							{
								throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs17"), new object[2]
								{
									m_AudienceInfo.AudienceName,
									(j + 1).ToString(NumberFormatInfo.CurrentInfo)
								}));
							}
						}
						else if (")" == text3)
						{
							if (j == 0 || (flag3 && ")" != text4))
							{
								throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs18"), new object[2]
								{
									m_AudienceInfo.AudienceName,
									(j + 1).ToString(NumberFormatInfo.CurrentInfo)
								}));
							}
							num3++;
							num5--;
						}
						else
						{
							if (j == 0)
							{
								throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs19"), new object[1] { m_AudienceInfo.AudienceName }));
							}
							if (flag3 && ")" != text4)
							{
								throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs20"), new object[2]
								{
									m_AudienceInfo.AudienceName,
									(j + 1).ToString(NumberFormatInfo.CurrentInfo)
								}));
							}
						}
					}
					else
					{
						if (!flag3 && j != 0)
						{
							throw new AudienceGroupOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs21"), new object[2]
							{
								m_AudienceInfo.AudienceName,
								(j + 1).ToString(NumberFormatInfo.CurrentInfo)
							}));
						}
						if (flag3 && ")" == text4)
						{
							throw new AudienceGroupOperationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs22"), new object[2]
							{
								m_AudienceInfo.AudienceName,
								(j + 1).ToString(NumberFormatInfo.CurrentInfo)
							}));
						}
					}
					flag3 = flag;
					text4 = text3;
					if (!flag)
					{
						ArrayList audienceOperator2 = m_AudienceManager.GetAudienceOperator(leftContent);
						if (audienceOperator2 == null)
						{
							throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs12"), new object[1] { m_AudienceInfo.AudienceName }));
						}
						bool flag6 = false;
						for (int k = 0; k < audienceOperator2.Count; k++)
						{
							if (((AudienceOperator)audienceOperator2[k]).OperatorName == audienceOperator.OperatorName)
							{
								flag6 = true;
								break;
							}
						}
						if (!flag6)
						{
							throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs12"), new object[1] { m_AudienceInfo.AudienceName }));
						}
					}
					if (flag)
					{
						xmlTextWriter.WriteStartElement("QUERY");
						xmlTextWriter.WriteAttributeString("GroupOperator", text3);
						xmlTextWriter.WriteEndElement();
						continue;
					}
					xmlTextWriter.WriteStartElement("QUERY");
					if (audienceLeftContent == null)
					{
						xmlTextWriter.WriteAttributeString("LeftContent", ((AudienceRuleComponent)m_AudienceRulesList[j]).LeftContent);
					}
					else
					{
						xmlTextWriter.WriteAttributeString("LeftContent", audienceLeftContent.Name);
					}
					xmlTextWriter.WriteAttributeString("Property", flag4 ? "1" : "0");
					xmlTextWriter.WriteAttributeString("Operator", text3);
					xmlTextWriter.WriteAttributeString("RightContent", PropertyValue);
					xmlTextWriter.WriteAttributeString("bNot", flag5 ? "1" : "0");
					xmlTextWriter.WriteEndElement();
				}
				xmlTextWriter.WriteEndElement();
				xmlTextWriter.WriteEndElement();
				xmlTextWriter.Close();
				if (num2 != num3)
				{
					throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs23"), new object[1] { m_AudienceInfo.AudienceName }));
				}
				if (flag && ")" != text3)
				{
					throw new AudienceOperatorException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs24"), new object[1] { m_AudienceInfo.AudienceName }));
				}
				text2 = null;
				text = null;
				try
				{
					using SqlCommand sqlCommand2 = new SqlCommand();
					string dbSchema2;
					SqlSession profileDatabaseSqlSession2 = m_AudienceSiteInfo.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema2);
					sqlCommand2.CommandType = CommandType.StoredProcedure;
					sqlCommand2.SetCommandText(dbSchema2, Microsoft.Office.Server.Audience.AudienceGlobal.ORGLE_UpdateOrgleRules);
					sqlCommand2.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
					sqlCommand2.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
					sqlCommand2.Parameters.Add("@OrgleRuleList", SqlDbType.Xml).Value = stringWriter.ToString();
					using SqlDataReader sqlDataReader2 = profileDatabaseSqlSession2.ExecuteReader(sqlCommand2);
					while (sqlDataReader2.Read())
					{
						if ((int)sqlDataReader2["Error"] == 0)
						{
							continue;
						}
						if ((int)sqlDataReader2["Error"] == -1000)
						{
							throw new AudienceInCompilationException(StringResourceManager.GetString("Exception_Audience_cs25"));
						}
						if (text2 == null)
						{
							text2 = "Error in updating" + m_AudienceInfo.AudienceName + " Audience rules: ";
						}
						else
						{
							if (sqlDataReader2["XMLOrlgeNameERR"] != DBNull.Value)
							{
								text2 += " Audience Name can't find";
							}
							if (sqlDataReader2["XMLOrgleQueryErr"] != DBNull.Value)
							{
								text2 += "Left Content is not known property ";
							}
							if (sqlDataReader2["XMLOrgleOpErr"] != DBNull.Value)
							{
								text2 += " Operator is not correct";
							}
							if (sqlDataReader2["XMLRulesOverflow"] != DBNull.Value)
							{
								text2 += " rule definition over the size limit, trim down please";
							}
						}
						throw new AudienceExecutionException(text2);
					}
				}
				catch (AudienceInCompilationException)
				{
					throw;
				}
				catch (AudienceExecutionException)
				{
					throw;
				}
				catch (SqlException ex7)
				{
					ULS.SendTraceTag(1647458167u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Audience.Commit() SQL Exception (Name = '{0}'): {1}.", m_AudienceInfo.AudienceName, ex7);
					text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs26"), new object[2]
					{
						m_AudienceInfo.AudienceName,
						ex7.Number.ToString(NumberFormatInfo.InvariantInfo)
					});
					throw new AudienceExecutionException(text);
				}
				catch (Exception ex8)
				{
					ULS.SendTraceTag(1647458168u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Audience.Commit() Exception (Name = '{0}'): {1}.", m_AudienceInfo.AudienceName, ex8);
					text = string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs27"), new object[2] { m_AudienceInfo.AudienceName, ex8.Message });
					throw new AudienceExecutionException(text);
				}
				finally
				{
					if (text != null)
					{
						Microsoft.Office.Server.Audience.AudienceJobClass._LogCritical("AudienceOM : " + text, null);
					}
					if (text2 != null)
					{
						Microsoft.Office.Server.Audience.AudienceJobClass._Log("AudienceOM : " + text2, null);
					}
				}
				m_AudienceRuleChanged = false;
				m_AudienceMemberChanged = true;
			}
			m_AudienceInfo.CommitNewGroupOperation();
			m_AuidenceGroupOperationChanged = false;
		}
	}

	/// <summary>Causes Microsoft Office SharePoint Server 2007 to reload the membership information for this audience.</summary>
	public void ReloadMembership()
	{
		m_AudienceMemberChanged = true;
	}

	/// <summary>Gets an ArrayList of <see cref="T:Microsoft.Office.Server.Audience.UserInfo" /> objects that contains membership information for this audience.</summary>
	/// <returns>An object that represents the list of <see cref="T:Microsoft.Office.Server.Audience.UserInfo" /> objects that contain membership information.</returns>
	public ArrayList GetMembership()
	{
		if (m_AudienceMemberChanged || m_bInCompilation)
		{
			_LoadAudienceMemberShip();
		}
		if (m_bInCompilation)
		{
			throw new AudienceInCompilationException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_Audience_cs9"), new object[1] { m_AudienceInfo.AudienceName }));
		}
		return m_MembershipList;
	}
}
