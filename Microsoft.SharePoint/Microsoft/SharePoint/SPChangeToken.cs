using System;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents the unique sequential location of a change within the change log.</summary>
[ClientCallableType(Name = "ChangeToken", ServerTypeId = "{41c5be82-b5bf-4b5a-9712-97111fb87686}", ValueObject = true)]
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPChangeToken
{
	internal const int CurrentVersion = 1;

	private int m_version;

	private SPChangeCollection.CollectionScope m_scope;

	private Guid m_scopeGuid;

	internal static DateTime InvalidChangeTime = DateTime.MinValue;

	internal static long InvalidChangeNumber = -1L;

	private DateTime m_changeTime;

	private long m_changeNumber;

	/// <summary>Gets the scope of the changes, which can be a list, Web site, site collection, or content database.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPChangeCollection.CollectionScope" /> value that indicates the scope.</returns>
	public SPChangeCollection.CollectionScope Scope => m_scope;

	/// <summary>Gets the GUID of the list, Web site, site collection or content database object for which this is a valid change token.</summary>
	/// <returns>A GUID that identifies the object. </returns>
	public Guid ScopeId => m_scopeGuid;

	internal DateTime ChangeTime => m_changeTime;

	internal long ChangeNumber => m_changeNumber;

	[ClientCallable]
	internal string StringValue
	{
		get
		{
			return ToString();
		}
		[ClientCallableExceptionConstraint(FixedId = "a", ErrorType = typeof(FormatException), ErrorCode = 0, Condition = "Input string for either of the 5 sections in the change token is not in a correct format.\r\n                          This could happen if the first, second, fourth or fifth section doesn't have a string representation for number, or\r\n                          the third section doesn't have a string representation for a CSOM GUID that contains 32 ditigs with 4 dashes {xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx}")]
		[ClientCallableExceptionConstraint(FixedId = "b", ErrorType = typeof(InvalidOperationException), ErrorCode = 0, Condition = "The number of semicolon seprated tokens is not 5, or the verion number for the first token value is not 1")]
		[ClientCallableExceptionConstraint(FixedId = "c", ErrorType = typeof(OverflowException), ErrorCode = 0, Condition = "Input string for the first or second section is either too large or too small for a CSOM Int32.\r\n                          Input string for the fourth or fifth section is either too large or too small for a CSOM Int64.")]
		set
		{
			ParseChangeToken(value);
		}
	}

	internal SPChangeToken()
	{
		m_changeTime = InvalidChangeTime;
		m_changeNumber = InvalidChangeNumber;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPChangeToken" /> class, based on its serialized form.</summary>
	/// <param name="strChangeToken">A string representation of a change token.</param>
	public SPChangeToken(string strChangeToken)
		: this()
	{
		ParseChangeToken(strChangeToken);
	}

	internal SPChangeToken(int version, SPChangeCollection.CollectionScope scope, Guid scopeId, long changeNumber, DateTime changeTime)
	{
		m_version = version;
		m_scope = scope;
		m_scopeGuid = scopeId;
		m_changeNumber = changeNumber;
		m_changeTime = changeTime;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPChangeToken" /> class to a specified change collection scope, corresponding object identifier (ID), and change time.</summary>
	/// <param name="scope">An <see cref="T:Microsoft.SharePoint.SPChangeCollection.CollectionScope" /> value that specifies the scope of the change token, which can be a list, Web site, site collection, or content database.</param>
	/// <param name="scopeId">A GUID that specifies the ID the <see cref="T:Microsoft.SharePoint.SPList" />, <see cref="T:Microsoft.SharePoint.SPWeb" />, <see cref="T:Microsoft.SharePoint.SPSite" />, or <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> object.</param>
	/// <param name="changeTime">A System.DateTime structure that specifies the time of a change. Times in the change log are specified in Coordinated Universal Time (UTC) format.</param>
	public SPChangeToken(SPChangeCollection.CollectionScope scope, Guid scopeId, DateTime changeTime)
	{
		m_version = 1;
		m_scope = scope;
		m_scopeGuid = scopeId;
		m_changeTime = changeTime;
		m_changeNumber = InvalidChangeNumber;
	}

	internal SPChangeToken(SPChangeCollection.CollectionScope scope, Guid scopeId, long changeNumber)
	{
		m_version = 1;
		m_scope = scope;
		m_scopeGuid = scopeId;
		m_changeNumber = changeNumber;
		m_changeTime = InvalidChangeTime;
	}

	internal SPChangeToken(SPSite site)
	{
		m_version = 1;
		m_scope = SPChangeCollection.CollectionScope.Site;
		m_scopeGuid = site.ID;
		GetCurrentChange(site.ContentDatabase.SqlSession, out m_changeNumber, out m_changeTime);
	}

	internal SPChangeToken(SPWeb web)
	{
		m_version = 1;
		m_scope = SPChangeCollection.CollectionScope.Web;
		m_scopeGuid = web.ID;
		GetCurrentChange(web.Site.SqlSession, out m_changeNumber, out m_changeTime);
	}

	internal SPChangeToken(SPList list)
	{
		m_version = 1;
		m_scope = SPChangeCollection.CollectionScope.List;
		m_scopeGuid = list.ID;
		GetCurrentChange(list.ParentWeb.Site.SqlSession, out m_changeNumber, out m_changeTime);
	}

	internal SPChangeToken(SPContentDatabase db)
	{
		m_version = 1;
		m_scope = SPChangeCollection.CollectionScope.ContentDB;
		m_scopeGuid = db.Id;
		GetCurrentChange(db.SqlSession, out m_changeNumber, out m_changeTime);
	}

	internal SPChangeToken(SPChange change)
	{
		m_version = 1;
		m_scope = change.Changes.Scope;
		m_scopeGuid = change.Changes.ScopeId;
		m_changeTime = (DateTime)change.m_row[0];
		m_changeNumber = (long)change.m_row[1];
	}

	private void ParseChangeToken(string strChangeToken)
	{
		char[] separator = new char[1] { ';' };
		int num = 0;
		string[] array = strChangeToken.Split(separator);
		foreach (string text in array)
		{
			switch (num)
			{
			case 0:
				m_version = int.Parse(text, CultureInfo.InvariantCulture);
				break;
			case 1:
				m_scope = (SPChangeCollection.CollectionScope)int.Parse(text, CultureInfo.InvariantCulture);
				break;
			case 2:
				m_scopeGuid = new Guid(text);
				break;
			case 3:
				m_changeTime = new DateTime(long.Parse(text, CultureInfo.InvariantCulture));
				break;
			case 4:
				m_changeNumber = long.Parse(text, CultureInfo.InvariantCulture);
				break;
			}
			num++;
		}
		if (num != 5)
		{
			throw new InvalidOperationException();
		}
		if (m_version != 1)
		{
			throw new InvalidOperationException();
		}
	}

	/// <summary>Returns the serialized string that represents the change token.</summary>
	/// <returns>A string that contains the serialized representation of the change token.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		string[] array = new string[9]
		{
			m_version.ToString(CultureInfo.InvariantCulture),
			";",
			null,
			null,
			null,
			null,
			null,
			null,
			null
		};
		int scope = (int)m_scope;
		array[2] = scope.ToString(CultureInfo.InvariantCulture);
		array[3] = ";";
		array[4] = m_scopeGuid.ToString();
		array[5] = ";";
		array[6] = m_changeTime.Ticks.ToString(CultureInfo.InvariantCulture);
		array[7] = ";";
		array[8] = m_changeNumber.ToString(CultureInfo.InvariantCulture);
		return string.Concat(array);
	}

	/// <summary>Returns a Boolean value that indicates whether or not the two specified SPChangeToken objects are equal.</summary>
	/// <returns>true if the two objects are equal; otherwise, false.</returns>
	/// <param name="changeToken1">The first of the two SPChangeToken objects to compare.</param>
	/// <param name="changeToken2">The second of the two SPChangeToken objects to compare.</param>
	public static bool operator ==(SPChangeToken changeToken1, SPChangeToken changeToken2)
	{
		if ((object)changeToken1 == null || (object)changeToken2 == null)
		{
			return (object)changeToken1 == changeToken2;
		}
		if (changeToken1.m_version == changeToken2.m_version && changeToken1.m_scope == changeToken2.m_scope && changeToken1.m_scopeGuid == changeToken2.m_scopeGuid && changeToken1.m_changeTime == changeToken2.m_changeTime)
		{
			return changeToken1.m_changeNumber == changeToken2.m_changeNumber;
		}
		return false;
	}

	/// <summary>Returns a Boolean value that indicates whether or not the two specified SPChangeToken objects are unequal.</summary>
	/// <returns>true if the two objects are not equal; otherwise, false.</returns>
	/// <param name="changeToken1">The first of the two SPChangeToken objects to compare.</param>
	/// <param name="changeToken2">The second of the two SPChangeToken objects to compare.</param>
	public static bool operator !=(SPChangeToken changeToken1, SPChangeToken changeToken2)
	{
		return !(changeToken1 == changeToken2);
	}

	/// <summary>Determines if the current instance is equal to another object, possibly of unknown type.</summary>
	/// <returns>true if the current object is equal to the object passed in as an argument; otherwise, false.</returns>
	/// <param name="o">The <see cref="T:System.Object" /> to compare with the current instance of SPChangeToken. </param>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override bool Equals(object o)
	{
		SPChangeToken sPChangeToken = o as SPChangeToken;
		if (sPChangeToken == null)
		{
			return false;
		}
		return this == sPChangeToken;
	}

	/// <summary>Returns a hash code for this instance.</summary>
	/// <returns>A <see cref="T:System.Int32" /> value.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override int GetHashCode()
	{
		return m_scopeGuid.GetHashCode();
	}

	private long GetChangeNumberFromTime(SqlSession session, DateTime changeTime)
	{
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetChangeToken(changeTime, null))
		{
			using SqlDataReader sqlDataReader = session.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.Read())
			{
				return sqlDataReader.GetInt64(0);
			}
		}
		return -1L;
	}

	private DateTime GetChangeTimeFromNumber(SqlSession session, long changeTime)
	{
		using (SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetChangeToken(null, changeTime))
		{
			using SqlDataReader sqlDataReader = session.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.Read())
			{
				return sqlDataReader.GetDateTime(0);
			}
		}
		return DateTime.MinValue;
	}

	private void GetCurrentChange(SqlSession session, out long changeNumber, out DateTime changeTime)
	{
		changeTime = (DateTime)SqlDateTime.MinValue;
		changeNumber = -1L;
		using (new SPSecurityOnOperationScope(SPSecurity.SPOperationCode.ReadOnlyNoPermissionCheck, new SPNoCheckSecurableObject()))
		{
			using SPSqlCommand sPSqlCommand = SPStoredProceduresContent.proc_GetCurrent();
			using SqlDataReader sqlDataReader = session.ExecuteReader(sPSqlCommand);
			if (sqlDataReader.Read())
			{
				changeTime = sqlDataReader.GetDateTime(0);
				changeNumber = sqlDataReader.GetInt64(1);
			}
		}
	}
}
