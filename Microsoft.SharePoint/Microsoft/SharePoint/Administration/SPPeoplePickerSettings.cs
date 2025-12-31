using System;
using System.Collections.ObjectModel;
using System.DirectoryServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents settings that are used in the People Picker control to select users, distribution lists, and security groups within the Windows SharePoint Services user interface.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPPeoplePickerSettings : SPAutoSerializingObject
{
	[Persisted]
	private Collection<SPPeoplePickerSearchActiveDirectoryDomain> m_SearchActiveDirectoryDomains;

	[Persisted]
	private string m_ActiveDirectoryCustomQuery;

	[Persisted]
	private string m_ActiveDirectoryCustomFilter;

	[Persisted]
	private bool m_OnlySearchWithinSiteCollection;

	[Persisted]
	private bool m_PeopleEditorOnlyResolveWithinSiteCollection;

	[Persisted]
	private bool m_NoWindowsAccountsForNonWindowsAuthenticationMode = true;

	[Persisted]
	private Collection<string> m_DistributionListSearchDomains;

	[Persisted]
	private Collection<string> m_ServiceAccountDirectoryPaths;

	[Persisted]
	private int m_ActiveDirectorySearchTimeout = SPUserUtility.DefaultActiveDirectorySearchTimeout;

	[Persisted]
	private ReferralChasingOption m_ReferralChasingOption;

	[Persisted]
	private bool m_ActiveDirectoryRestrictIsolatedLevel;

	[Persisted]
	private bool m_AllowLocalAccount = true;

	/// <summary>Gets the domain forests that the People Picker control searches.</summary>
	/// <returns>A collection of <see cref="T:Microsoft.SharePoint.Administration.SPPeoplePickerSearchActiveDirectoryDomain" /> objects that represent the domain forests.</returns>
	public Collection<SPPeoplePickerSearchActiveDirectoryDomain> SearchActiveDirectoryDomains
	{
		get
		{
			Collection<SPPeoplePickerSearchActiveDirectoryDomain> collection = m_SearchActiveDirectoryDomains;
			if (collection == null)
			{
				collection = (m_SearchActiveDirectoryDomains = new Collection<SPPeoplePickerSearchActiveDirectoryDomain>());
			}
			return collection;
		}
	}

	/// <summary>Gets or sets the custom query that is sent to Active Directory Domain Services.</summary>
	/// <returns>A string that specifies the custom query.</returns>
	public string ActiveDirectoryCustomQuery
	{
		get
		{
			return m_ActiveDirectoryCustomQuery;
		}
		set
		{
			m_ActiveDirectoryCustomQuery = value;
		}
	}

	/// <summary>Gets or sets a customized query filter to send to Active Directory Domain Services (ADDS).</summary>
	/// <returns>A string that contains the customized query filter.</returns>
	public string ActiveDirectoryCustomFilter
	{
		get
		{
			return m_ActiveDirectoryCustomFilter;
		}
		set
		{
			m_ActiveDirectoryCustomFilter = value;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether to search only the current site collection.</summary>
	/// <returns>true to search only the current site collection; otherwise, false.</returns>
	public bool OnlySearchWithinSiteCollection
	{
		get
		{
			return m_OnlySearchWithinSiteCollection;
		}
		set
		{
			m_OnlySearchWithinSiteCollection = value;
		}
	}

	public bool PeopleEditorOnlyResolveWithinSiteCollection
	{
		get
		{
			return m_PeopleEditorOnlyResolveWithinSiteCollection;
		}
		set
		{
			m_PeopleEditorOnlyResolveWithinSiteCollection = value;
		}
	}

	/// <summary>Gets a list of Domain Name System (DNS) names of Active Directory domains or forests that Windows SharePoint Services uses to search the distribution list. </summary>
	/// <returns>A generic Collection object that contains the DNS names of Active Directory domains or forests. </returns>
	public Collection<string> DistributionListSearchDomains
	{
		get
		{
			Collection<string> collection = m_DistributionListSearchDomains;
			if (collection == null)
			{
				collection = (m_DistributionListSearchDomains = new Collection<string>());
			}
			return collection;
		}
	}

	/// <summary>Gets or sets the amount of time before Active Directory search times out.</summary>
	/// <returns>A System.TimeSpan structure that specifies the amount of time before Active Directory search times out.</returns>
	public TimeSpan ActiveDirectorySearchTimeout
	{
		get
		{
			return new TimeSpan(0, 0, m_ActiveDirectorySearchTimeout);
		}
		set
		{
			m_ActiveDirectorySearchTimeout = (int)value.TotalSeconds;
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether the people picker should search Windows accounts when the current port uses forms authentication.</summary>
	/// <returns>true if the people picker should search Windows accounts when the current port uses forms authentication; otherwise, false.</returns>
	public bool NoWindowsAccountsForNonWindowsAuthenticationMode
	{
		get
		{
			return m_NoWindowsAccountsForNonWindowsAuthenticationMode;
		}
		set
		{
			m_NoWindowsAccountsForNonWindowsAuthenticationMode = value;
		}
	}

	public Collection<string> ServiceAccountDirectoryPaths
	{
		get
		{
			Collection<string> collection = m_ServiceAccountDirectoryPaths;
			if (collection == null)
			{
				collection = (m_ServiceAccountDirectoryPaths = new Collection<string>());
			}
			return collection;
		}
	}

	public ReferralChasingOption ReferralChasingOption
	{
		get
		{
			return m_ReferralChasingOption;
		}
		set
		{
			m_ReferralChasingOption = value;
		}
	}

	public bool ActiveDirectoryRestrictIsolatedNameLevel
	{
		get
		{
			return m_ActiveDirectoryRestrictIsolatedLevel;
		}
		set
		{
			m_ActiveDirectoryRestrictIsolatedLevel = value;
		}
	}

	public bool AllowLocalAccount
	{
		get
		{
			return m_AllowLocalAccount;
		}
		set
		{
			m_AllowLocalAccount = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPPeoplePickerSettings" /> class.</summary>
	public SPPeoplePickerSettings()
	{
	}
}
