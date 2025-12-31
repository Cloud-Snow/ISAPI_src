using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Security;
using System.Security.Permissions;
using System.Security.Principal;
using System.Text;
using System.Web;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPSite" /> objects or site collections on a virtual server.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPSiteCollection : SPBaseCollection, IEnumerable<SPSite>, ICollection, IEnumerable
{
	internal enum Scope
	{
		WebApplication,
		ContentDatabase
	}

	internal enum CollectionType
	{
		All,
		Redirected,
		NonRedirected,
		Upgraded
	}

	private SPWebApplication m_Application;

	private SPUrlZone m_Zone;

	private SPContentDatabase m_Database;

	private IList<string> m_Names;

	private bool m_bInited;

	private Scope m_Scope;

	private CollectionType m_CollectionType;

	/// <summary>Gets the server-relative URLs of all the <see cref="T:Microsoft.SharePoint.SPSite" /> objects in the collection.</summary>
	/// <returns>A string array that contains the server-relative URLs of the site collections.</returns>
	public string[] Names
	{
		get
		{
			EnsureSiteCollection();
			if (m_Names is List<string> list)
			{
				return list.ToArray();
			}
			string[] array = new string[m_Names.Count];
			m_Names.CopyTo(array, 0);
			return array;
		}
	}

	internal override bool IsDirty => !m_bInited;

	/// <summary>Gets the parent virtual server for the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the parent virtual server.</returns>
	[Obsolete]
	public SPVirtualServer VirtualServer => new SPVirtualServer(m_Application, m_Zone);

	/// <summary>Gets the Web application in which site collections within this collection are stored.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> object that represents the Web application. </returns>
	public SPWebApplication WebApplication => m_Application;

	/// <summary>Gets the number of <see cref="T:Microsoft.SharePoint.SPSite" /> objects in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of site collections.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			EnsureSiteCollection();
			return m_Names.Count;
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPSite" /> object at the specified index in the collection. In C#, this property is an indexer for the <see cref="T:Microsoft.SharePoint.Administration.SPSiteCollection" /> class.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the top-level site.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPSite this[int index]
	{
		get
		{
			EnsureSiteCollection();
			if (index < 0 || index >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return this[m_Names[index]];
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.SPSite" /> object at the specified server-relative URL in the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object.</returns>
	/// <param name="strSiteName">A string that contains the server-relative URL of the site object (for example, Site_Name or sites/Site_Name).</param>
	public SPSite this[string strSiteName]
	{
		get
		{
			if (strSiteName == null)
			{
				throw new ArgumentNullException("strSiteName");
			}
			Uri uri = WebApplication.GetResponseUri(m_Zone, strSiteName);
			ValidateSiteUrl(uri);
			SPSite sPSite = null;
			try
			{
				if (!IsAttached)
				{
					bool isHostHeader = false;
					bool flag = strSiteName.IndexOf("://", StringComparison.Ordinal) >= 0;
					if (!string.IsNullOrEmpty(strSiteName) && !SPUtilityInternal.StsStartsWith(strSiteName, "/") && !flag)
					{
						uri = new Uri(uri.Scheme + "://" + strSiteName);
						isHostHeader = true;
					}
					else if (flag)
					{
						isHostHeader = SPUnattachedDatabaseUtility.IsHostHeaderUrl(WebApplication, uri);
					}
					return new SPSite(m_Database, uri, isHostHeader);
				}
				sPSite = new SPSite(WebApplication.Farm, uri, contextSite: false);
				if (m_Scope == Scope.ContentDatabase)
				{
					if (m_Database.Id != sPSite.ContentDatabaseId)
					{
						sPSite = null;
					}
				}
				else if (m_Scope == Scope.WebApplication && sPSite.WebApplication.Id != WebApplication.Id)
				{
					sPSite = null;
				}
			}
			catch (FileNotFoundException)
			{
				sPSite = null;
			}
			return sPSite;
		}
	}

	internal bool IsAttached
	{
		get
		{
			if (m_Database != null && !m_Database.IsAttachedToFarm)
			{
				return false;
			}
			return true;
		}
	}

	internal SPSiteCollection(SPContentDatabase database, SPUrlZone urlZone)
		: this(database, urlZone, CollectionType.NonRedirected)
	{
	}

	internal SPSiteCollection(SPContentDatabase database, SPUrlZone urlZone, CollectionType collectionType)
	{
		m_Scope = Scope.ContentDatabase;
		m_Database = database;
		m_Application = database.WebApplication;
		m_Zone = urlZone;
		m_CollectionType = collectionType;
	}

	internal SPSiteCollection(SPWebApplication webApplication, SPUrlZone zone)
		: this(webApplication, zone, CollectionType.NonRedirected)
	{
	}

	internal SPSiteCollection(SPWebApplication webApplication, SPUrlZone zone, CollectionType collectionType)
	{
		m_Scope = Scope.WebApplication;
		m_Application = webApplication;
		m_Zone = zone;
		m_CollectionType = collectionType;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		EnsureSiteCollection();
		return this[iIndex];
	}

	internal override void Undirty()
	{
		EnsureSiteCollection();
	}

	/// <summary>Creates an <see cref="T:Microsoft.SharePoint.SPSite" /> object based on the specified URL and on the user name and e-mail address of the owner of the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the new site collection.</returns>
	/// <param name="siteUrl">A string that contains the server-relative URL for the site collection (for example, Site_Name or sites/Site_Name).</param>
	/// <param name="ownerLogin">A string that contains the user name of the owner of the site collection (for example, Domain\User). In Active Directory Domain Services account creation mode, the <paramref name="strOwnerLogin" /> parameter must contain a value even if the value does not correspond to an actual user name.</param>
	/// <param name="ownerEmail">A string that contains the e-mail address of the owner of the site collection.</param>
	public SPSite Add(string siteUrl, string ownerLogin, string ownerEmail)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.LCID = (uint)SPGlobal.ServerCulture.LCID;
		sPSiteCollectionAddParameters.WebTemplate = "STS";
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerLogin;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		return Add(sPSiteCollectionAddParameters);
	}

	/// <summary>Creates an <see cref="T:Microsoft.SharePoint.SPSite" /> object in the collection based on the specified URL, title, description, locale identifier (LCID), and site definition or site template, as well as on the user name, user display name, and e-mail address of the owner of the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the new site collection.</returns>
	/// <param name="siteUrl">A string that contains the server-relative URL for the site object (for example, Site_Name or sites/Site_Name).</param>
	/// <param name="title">A string that contains the e-mail address of the owner of the site object.</param>
	/// <param name="description">A string that contains the description for the site object.</param>
	/// <param name="nLCID">An unsigned 32-bit integer that specifies the LCID for the site object.</param>
	/// <param name="webTemplate">A string that specifies the site definition or site template for the site object. Specify null to create a site without applying a template to it. For a list of default site definitions, see Remarks. </param>
	/// <param name="ownerLogin">A string that contains the user name of the owner of the site object (for example, Domain\User). In Active Directory Domain Services account creation mode, the <paramref name="strOwnerLogin" /> parameter must contain a value even if the value does not correspond to an actual user name.</param>
	/// <param name="ownerName">A string that contains the display name of the owner of the site object.</param>
	/// <param name="ownerEmail">A string that contains the e-mail address of the owner of the site object.</param>
	public SPSite Add(string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		return Add(sPSiteCollectionAddParameters);
	}

	/// <summary>Creates an <see cref="T:Microsoft.SharePoint.SPSite" /> object in the collection based on the specified URL, title, description, locale identifier (LCID), and site definition or site template, as well as on the user name, user display name, and e-mail address of the owner of the site collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the new site collection.</returns>
	/// <param name="siteUrl">A string that contains the server-relative URL for the site object (for example, Site_Name or sites/Site_Name).</param>
	/// <param name="title">A string that contains the e-mail address of the owner of the site object.</param>
	/// <param name="description">A string that contains the description for the site object.</param>
	/// <param name="nLCID">An unsigned 32-bit integer that specifies the LCID for the site object.</param>
	/// <param name="webTemplate">A string that specifies the site definition or site template for the site object. Specify null to create a site without applying a template to it. For a list of default site definitions, see Remarks.</param>
	/// <param name="ownerLogin">A string that contains the user name of the owner of the site object (for example, Domain\User). In Active Directory Domain Services account creation mode, the <paramref name="strOwnerLogin" /> parameter must contain a value even if the value does not correspond to an actual user name.</param>
	/// <param name="ownerName">A string that contains the display name of the owner of the site object.</param>
	/// <param name="ownerEmail">A string that contains the e-mail address of the owner of the site object.</param>
	/// <param name="secondaryContactLogin">A string that contains the user name of a secondary contact for the site object (for example, Domain \User).</param>
	/// <param name="secondaryContactName">A string that contains the display name of a secondary contact for the site object.</param>
	/// <param name="secondaryContactEmail">A string that contains the e-mail address of a secondary contact for the site object.</param>
	public SPSite Add(string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		return Add(sPSiteCollectionAddParameters);
	}

	public SPSite Add(string siteUrl, string title, string description, uint nLCID, int compatibilityLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		return Add(sPSiteCollectionAddParameters);
	}

	/// <summary>Creates an <see cref="T:Microsoft.SharePoint.SPSite" /> object in the collection based on the specified URL, title, description, locale identifier (LCID), and site definition or site template, as well as on the user names, user display names, and e-mail addresses of both the collection owner and a secondary contact.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the new site collection.</returns>
	/// <param name="siteUrl">A string that contains the server-relative URL for the site object (for example, Site_Name or sites/Site_Name).</param>
	/// <param name="title">A string that contains the e-mail address of the owner of the site object.</param>
	/// <param name="description">A string that contains the description for the site object.</param>
	/// <param name="nLCID">An unsigned 32-bit integer that specifies the LCID for the site object.</param>
	/// <param name="webTemplate">A string that specifies the site definition or site template for the site object. Specify null to create a site without applying a template to it. For a list of default site definitions, see Remarks.</param>
	/// <param name="ownerLogin">A string that contains the user name of the owner of the site object (for example, Domain\User). In Active Directory Domain Services account creation mode, the <paramref name="strOwnerLogin" /> parameter must contain a value even if the value does not correspond to an actual user name.</param>
	/// <param name="ownerName">A string that contains the display name of the owner of the site object.</param>
	/// <param name="ownerEmail">A string that contains the e-mail address of the owner of the site object.</param>
	/// <param name="secondaryContactLogin">A string that contains the user name of a secondary contact for the site object (for example, Domain \User).</param>
	/// <param name="secondaryContactName">A string that contains the display name of a secondary contact for the site object.</param>
	/// <param name="secondaryContactEmail">A string that contains the e-mail address of a secondary contact for the site object.</param>
	/// <param name="useHostHeaderAsSiteName">true if the site collection is identified by the host header; false if it is identified by the relative path.</param>
	public SPSite Add(string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, bool useHostHeaderAsSiteName)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = useHostHeaderAsSiteName;
		return Add(sPSiteCollectionAddParameters);
	}

	public SPSite Add(string siteUrl, string title, string description, uint nLCID, int compatibiliyLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, bool useHostHeaderAsSiteName)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibiliyLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = useHostHeaderAsSiteName;
		return Add(sPSiteCollectionAddParameters);
	}

	public SPSite Add(SPSiteSubscription siteSubscription, string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, bool useHostHeaderAsSiteName)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = useHostHeaderAsSiteName;
		return Add(sPSiteCollectionAddParameters);
	}

	public SPSite Add(SPSiteSubscription siteSubscription, string siteUrl, string title, string description, uint nLCID, int compatibilityLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, bool useHostHeaderAsSiteName)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = useHostHeaderAsSiteName;
		return Add(sPSiteCollectionAddParameters);
	}

	/// <summary>Creates an <see cref="T:Microsoft.SharePoint.SPSite" /> object in the collection based on the specified URL, title, description, locale identifier (LCID), and site definition or site template, as well as on the user names, user display names, and e-mail addresses of both the collection owner and a secondary contact, and on the database server, name for the new database, and the user name and password of the database administrator.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPSite" /> object that represents the new site collection.</returns>
	/// <param name="siteUrl">A string that contains the server-relative URL for the site object (for example, Site_Name or sites/Site_Name).</param>
	/// <param name="title">A string that contains the e-mail address of the owner of the site object.</param>
	/// <param name="description">A string that contains the description for the site object.</param>
	/// <param name="nLCID">An unsigned 32-bit integer that specifies the LCID for the site object.</param>
	/// <param name="webTemplate">A string that specifies the site definition or site template for the site object. Specify null to create a site without applying a template to it. For a list of default site definitions, see Remarks.</param>
	/// <param name="ownerLogin">A string that contains the user name of the owner of the site object (for example, Domain\User). In Active Directory Domain Services account creation mode, the <paramref name="strOwnerLogin" /> parameter must contain a value even if the value does not correspond to an actual user name.</param>
	/// <param name="ownerName">A string that contains the display name of the owner of the site object.</param>
	/// <param name="ownerEmail">A string that contains the e-mail address of the owner of the site object.</param>
	/// <param name="secondaryContactLogin">A string that contains the user name of a secondary contact for the site object (for example, Domain \User).</param>
	/// <param name="secondaryContactName">A string that contains the display name of a secondary contact for the site object.</param>
	/// <param name="secondaryContactEmail">A string that contains the e-mail address of a secondary contact for the site object.</param>
	/// <param name="databaseServer">A string that identifies the database server.</param>
	/// <param name="databaseName">A string that contains the name for the new database that is created.</param>
	/// <param name="userName">A string that contains the user name of the database administrator (for example, Domain\User).</param>
	/// <param name="password">A string that contains the password for the database administrator.</param>
	public SPSite Add(string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, string databaseServer, string databaseName, string userName, string password)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.DatabaseServer = databaseServer;
		sPSiteCollectionAddParameters.DatabaseName = databaseName;
		sPSiteCollectionAddParameters.UserName = userName;
		sPSiteCollectionAddParameters.Password = password;
		return Add(sPSiteCollectionAddParameters);
	}

	public SPSite Add(string siteUrl, string title, string description, uint nLCID, int compatibilityLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, string databaseServer, string databaseName, string userName, string password)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.DatabaseServer = databaseServer;
		sPSiteCollectionAddParameters.DatabaseName = databaseName;
		sPSiteCollectionAddParameters.UserName = userName;
		sPSiteCollectionAddParameters.Password = password;
		return Add(sPSiteCollectionAddParameters);
	}

	public SPSite Add(SPSiteSubscription siteSubscription, string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, string databaseServer, string databaseName, string userName, string password)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.DatabaseServer = databaseServer;
		sPSiteCollectionAddParameters.DatabaseName = databaseName;
		sPSiteCollectionAddParameters.UserName = userName;
		sPSiteCollectionAddParameters.Password = password;
		return Add(sPSiteCollectionAddParameters);
	}

	public SPSite Add(SPSiteSubscription siteSubscription, string siteUrl, string title, string description, uint nLCID, int compatibilityLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, string databaseServer, string databaseName, string userName, string password)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.DatabaseServer = databaseServer;
		sPSiteCollectionAddParameters.DatabaseName = databaseName;
		sPSiteCollectionAddParameters.UserName = userName;
		sPSiteCollectionAddParameters.Password = password;
		return Add(sPSiteCollectionAddParameters);
	}

	internal SPSite Add(SPSiteSubscription siteSubscription, string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, string databaseServer, string databaseName, string userName, string password, string strQuotaTemplate, string sscRootWebUrl, bool bUseHostHeaderAsSiteName)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.DatabaseServer = databaseServer;
		sPSiteCollectionAddParameters.DatabaseName = databaseName;
		sPSiteCollectionAddParameters.UserName = userName;
		sPSiteCollectionAddParameters.Password = password;
		sPSiteCollectionAddParameters.QuotaTemplate = strQuotaTemplate;
		sPSiteCollectionAddParameters.SSCRootWebUrl = sscRootWebUrl;
		sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = bUseHostHeaderAsSiteName;
		return Add(sPSiteCollectionAddParameters);
	}

	internal SPSite Add(SPSiteSubscription siteSubscription, string siteUrl, string title, string description, uint nLCID, int compatibilityLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, string databaseServer, string databaseName, string userName, string password, string strQuotaTemplate, string sscRootWebUrl, bool bUseHostHeaderAsSiteName)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.DatabaseServer = databaseServer;
		sPSiteCollectionAddParameters.DatabaseName = databaseName;
		sPSiteCollectionAddParameters.UserName = userName;
		sPSiteCollectionAddParameters.Password = password;
		sPSiteCollectionAddParameters.QuotaTemplate = strQuotaTemplate;
		sPSiteCollectionAddParameters.SSCRootWebUrl = sscRootWebUrl;
		sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = bUseHostHeaderAsSiteName;
		return Add(sPSiteCollectionAddParameters);
	}

	internal static void ValidateSiteCompatibilityLevel(SPWebApplication application, SPSiteSubscription siteSubscription, int compatibilityLevel)
	{
		if (!Microsoft.SharePoint.Utilities.SPUtility.IsValidCompatibilityLevel(compatibilityLevel))
		{
			throw new SPException(SPResource.GetString("InvalidCompatibilityLevel", compatibilityLevel));
		}
		SPCompatibilityRange sPCompatibilityRange = null;
		if (siteSubscription != null)
		{
			sPCompatibilityRange = SPTenantAdmin.GetEffectiveCompatibilityRange(application, siteSubscription);
			if (!sPCompatibilityRange.IsValid(compatibilityLevel))
			{
				throw new SPException(SPResource.GetString("UnsupportedCompatibilityLevelSiteSubscription", compatibilityLevel, siteSubscription.Id, sPCompatibilityRange.Serialize()));
			}
		}
		else if (application != null)
		{
			sPCompatibilityRange = application.CompatibilityRange;
			if (!sPCompatibilityRange.IsValid(compatibilityLevel))
			{
				throw new SPException(SPResource.GetString("UnsupportedCompatibilityLevelWebApp", compatibilityLevel, application.Id, sPCompatibilityRange.Serialize()));
			}
		}
	}

	internal static void ValidateSiteUrlEx(SPWebApplication application, SPUrlZone zone, ref string siteUrl, bool useHostHeaderAsSiteName, out Uri fullUri, out string strFullUrl)
	{
		string text = siteUrl;
		int num;
		if (SPUtilityInternal.StsStartsWith(text, "http://"))
		{
			text = text.Substring(7);
			if ((num = text.IndexOf(':')) > 0)
			{
				text = text.Substring(num + 1);
			}
			if ((num = text.IndexOf('/')) > 0)
			{
				text = text.Substring(num);
			}
		}
		else if (SPUtilityInternal.StsStartsWith(text, "https://"))
		{
			text = text.Substring(8);
			if ((num = text.IndexOf(':')) > 0)
			{
				text = text.Substring(num + 1);
			}
			if ((num = text.IndexOf('/')) > 0)
			{
				text = text.Substring(num);
			}
		}
		if ((num = SPUtilityInternal.IndexOfIllegalCharInUrlPath(text)) >= 0)
		{
			throw new SPException(SPResource.GetString("ContainsIllegalChar", text, text[num]));
		}
		if (!useHostHeaderAsSiteName)
		{
			fullUri = application.GetResponseUri(zone, siteUrl);
		}
		else
		{
			fullUri = new Uri(siteUrl);
			if (fullUri.IsLoopback)
			{
				throw new ArgumentException(SPResource.GetString("HostHeaderModeUrlCannotContainLoopbackAddress", fullUri.OriginalString));
			}
			if (SPAlternateUrl.Lookup(SPAlternateUrl.Canonicalize(fullUri)) != null)
			{
				throw new ArgumentException(SPResource.GetString("HostHeaderModeUrlCannotMatchAlternateAccessUrl", fullUri.OriginalString));
			}
			Uri uri = SPAlternateUrl.Canonicalize(fullUri);
			if (!uri.Equals(fullUri))
			{
				ISPSiteLookupInfo iSPSiteLookupInfo = SPSiteCache.LookupHostHeaderSite(uri, application.Farm);
				if (iSPSiteLookupInfo == null)
				{
					throw new ArgumentException(SPResource.GetString("HostHeaderSiteCreationRequiresExistingHostHeaderRootSite", fullUri.ToString(), uri.ToString()));
				}
			}
		}
		if (useHostHeaderAsSiteName)
		{
			siteUrl = SPHttpUtility.UrlPathDecode(fullUri.OriginalString, allowHashParameter: false);
		}
		else
		{
			siteUrl = SPHttpUtility.UrlPathDecode(fullUri.AbsolutePath, allowHashParameter: false);
		}
		strFullUrl = fullUri.ToString();
		ValidateSiteUrl(fullUri);
		if (application.Prefixes.ContainsWildCardInclusion(siteUrl) || application.WebService.HostHeaderPrefixes.ContainsWildCardInclusion(siteUrl))
		{
			throw new SPException(SPResource.GetString("ContainsReservedName", strFullUrl));
		}
		siteUrl = siteUrl.TrimEnd('/');
		if (string.IsNullOrEmpty(siteUrl))
		{
			siteUrl = "/";
		}
	}

	internal SPSite Add(SPContentDatabase database, SPSiteSubscription siteSubscription, string siteUrl, string title, string description, uint nLCID, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, string quotaTemplate, string sscRootWebUrl, bool useHostHeaderAsSiteName)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.ContentDatabase = database;
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.QuotaTemplate = quotaTemplate;
		sPSiteCollectionAddParameters.SSCRootWebUrl = sscRootWebUrl;
		sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = useHostHeaderAsSiteName;
		return Add(sPSiteCollectionAddParameters);
	}

	internal SPSite Add(SPContentDatabase database, SPSiteSubscription siteSubscription, string siteUrl, string title, string description, uint nLCID, int compatibilityLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, string quotaTemplate, string sscRootWebUrl, bool useHostHeaderAsSiteName, string denyPermMaskGroupId = null)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.ContentDatabase = database;
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.QuotaTemplate = quotaTemplate;
		sPSiteCollectionAddParameters.SSCRootWebUrl = sscRootWebUrl;
		sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = useHostHeaderAsSiteName;
		sPSiteCollectionAddParameters.DenyPermMaskGroupId = denyPermMaskGroupId;
		return Add(sPSiteCollectionAddParameters);
	}

	internal SPSite Add(SPContentDatabase database, SPSiteSubscription siteSubscription, string siteUrl, string title, string description, uint nLCID, int compatibilityLevel, string webTemplate, string ownerLogin, string ownerName, string ownerEmail, string secondaryContactLogin, string secondaryContactName, string secondaryContactEmail, string quotaTemplate, string sscRootWebUrl, bool useHostHeaderAsSiteName, bool overrideCompatibilityRestriction)
	{
		SPSiteCollectionAddParameters sPSiteCollectionAddParameters = new SPSiteCollectionAddParameters();
		sPSiteCollectionAddParameters.ContentDatabase = database;
		sPSiteCollectionAddParameters.SiteSubscription = siteSubscription;
		sPSiteCollectionAddParameters.SiteUrl = siteUrl;
		sPSiteCollectionAddParameters.Title = title;
		sPSiteCollectionAddParameters.Description = description;
		sPSiteCollectionAddParameters.LCID = nLCID;
		sPSiteCollectionAddParameters.CompatibilityLevel = compatibilityLevel;
		sPSiteCollectionAddParameters.WebTemplate = webTemplate;
		sPSiteCollectionAddParameters.OwnerLogin = ownerLogin;
		sPSiteCollectionAddParameters.OwnerName = ownerName;
		sPSiteCollectionAddParameters.OwnerEmail = ownerEmail;
		sPSiteCollectionAddParameters.SecondaryContactLogin = secondaryContactLogin;
		sPSiteCollectionAddParameters.SecondaryContactName = secondaryContactName;
		sPSiteCollectionAddParameters.SecondaryContactEmail = secondaryContactEmail;
		sPSiteCollectionAddParameters.QuotaTemplate = quotaTemplate;
		sPSiteCollectionAddParameters.SSCRootWebUrl = sscRootWebUrl;
		sPSiteCollectionAddParameters.UseHostHeaderAsSiteName = useHostHeaderAsSiteName;
		sPSiteCollectionAddParameters.OverrideCompatibilityRestriction = overrideCompatibilityRestriction;
		return Add(sPSiteCollectionAddParameters);
	}

	public SPSite Add(SPSiteCollectionAddParameters param)
	{
		bool flag = true;
		try
		{
			return AddInternal(param);
		}
		catch (Exception)
		{
			flag = false;
			throw;
		}
		finally
		{
			string text = string.Format(CultureInfo.InvariantCulture, "Succeeded:{0};CreateFromSiteMaster:{1};EffectiveCreateFromSiteMaster:{2};CreatingSiteMaster:{3};Template:{4};Description:{5}", flag, param.CreateFromSiteMaster, param.EffectiveCreateFromSiteMaster, param.CreatingSiteMaster, string.IsNullOrEmpty(param.WebTemplate) ? "NULL" : param.WebTemplate, string.IsNullOrEmpty(param.Description) ? "NULL" : param.Description);
			ULS.SendMappedEventTag(4297173u, ULSEvent.eventWSSSiteCreationResult, text);
		}
	}

	internal SPSite AddInternal(SPSiteCollectionAddParameters param)
	{
		using SPMonitoredScope sPMonitoredScope = new SPMonitoredScope("Creating SPSite " + param.Title, TraceSeverity.Medium, new SPSqlQueryCounter(0));
		VerifyAttachState();
		if (param.CompatibilityLevel == 0)
		{
			param.CompatibilityLevel = Microsoft.SharePoint.Utilities.SPUtility.GetDefaultCompatibilityLevel(WebApplication, param.SiteSubscription);
		}
		if (param.OverrideCompatibilityRestriction)
		{
			if (!Microsoft.SharePoint.Utilities.SPUtility.IsValidCompatibilityLevel(param.CompatibilityLevel))
			{
				throw new SPException(SPResource.GetString("InvalidCompatibilityLevel", param.CompatibilityLevel));
			}
			if (!param.CreatingSiteMaster && !WebApplication.Farm.CurrentUserIsAdministrator())
			{
				throw new UnauthorizedAccessException();
			}
		}
		else
		{
			ValidateSiteCompatibilityLevel(WebApplication, param.SiteSubscription, param.CompatibilityLevel);
		}
		string siteUrl = param.SiteUrl;
		string userKey = null;
		string userKey2 = null;
		ValidateSiteUrlEx(WebApplication, m_Zone, ref siteUrl, param.UseHostHeaderAsSiteName, out var fullUri, out var strFullUrl);
		Uri uri = SPAlternateUrl.Canonicalize(fullUri);
		SPContentDatabase sPContentDatabase = param.ContentDatabase;
		if (null == sPContentDatabase)
		{
			if (!string.IsNullOrEmpty(param.DatabaseServer))
			{
				sPContentDatabase = WebApplication.ContentDatabases.Add(param.DatabaseServer, param.DatabaseName, param.UserName, param.Password, 2000, 5000, 0);
				WebApplication.Update();
			}
			else
			{
				sPContentDatabase = GetContentDatabaseForSiteCreation(param.SiteSubscription, param.UseHostHeaderAsSiteName, fullUri);
			}
		}
		bool flag = false;
		if (!(WebApplication is SPAdministrationWebApplication) && WebApplication.Farm.Services.GetValue<SPWebService>().CreateActiveDirectoryAccounts)
		{
			flag = true;
		}
		param.EffectiveCreateFromSiteMaster = sPContentDatabase.SiteMasterManager.GetEffectiveCreateFromSiteMasterFlag(param.CreateFromSiteMaster, param.WebTemplate, flag, param.CreatingSiteMaster, param.CompatibilityLevel);
		string output = string.Format(CultureInfo.InvariantCulture, "Creating site: Url [{0}] HostHeader [{1}] CreateFromMaster [{2}] EffectiveCreateFromSiteMaster [{3}] Database [{4}]", siteUrl, param.UseHostHeaderAsSiteName, param.CreateFromSiteMaster, param.EffectiveCreateFromSiteMaster, sPContentDatabase.Name);
		ULS.SendTraceTag(959802224u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, output);
		bool isWindowsAccount = false;
		SPPrincipalInfo sPPrincipalInfo = null;
		if (flag && param.OwnerLogin == "@\\@")
		{
			isWindowsAccount = true;
		}
		else
		{
			sPPrincipalInfo = GetSPPrincipalInfoFromContext(param.OwnerLogin, uri, ref isWindowsAccount, ref userKey);
			if (sPPrincipalInfo != null)
			{
				param.OwnerLogin = sPPrincipalInfo.LoginName;
			}
		}
		bool isWindowsAccount2 = false;
		if (!string.IsNullOrEmpty(param.SecondaryContactLogin))
		{
			if (flag && param.SecondaryContactLogin == "@\\@")
			{
				isWindowsAccount2 = true;
			}
			else
			{
				sPPrincipalInfo = GetSPPrincipalInfoFromContext(param.SecondaryContactLogin, uri, ref isWindowsAccount2, ref userKey2);
				if (sPPrincipalInfo != null)
				{
					param.SecondaryContactLogin = sPPrincipalInfo.LoginName;
				}
			}
		}
		try
		{
			Microsoft.SharePoint.Utilities.SPUtility.ValidateFormDigest();
		}
		catch (InvalidOperationException)
		{
		}
		bool flag2 = param.SSCRootWebUrl != null;
		SPRequest sPRequest = SPGlobal.CreateSPRequestAndSetIdentity(string.Format(CultureInfo.InvariantCulture, "Site Creation: {0}", new object[1] { siteUrl }), flag2, siteUrl);
		ULS.SendTraceTag(959802225u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Creating top level site at {0}", strFullUrl);
		Guid guid = WebApplication.ConfigurationDatabase.CreateSite(WebApplication, sPContentDatabase, siteUrl, param.UseHostHeaderAsSiteName);
		Version schemaVersion = sPContentDatabase.SchemaVersion;
		int iDatabaseVersionMajor = ((!(schemaVersion == null)) ? schemaVersion.Major : 0);
		int iDatabaseVersionMinor = ((!(schemaVersion == null)) ? schemaVersion.Minor : 0);
		int iDatabaseVersionBuild = ((!(schemaVersion == null)) ? schemaVersion.Build : 0);
		int iDatabaseVersionRevision = ((!(schemaVersion == null)) ? schemaVersion.Revision : 0);
		Version storedProceduresSchemaVersion = sPContentDatabase.StoredProceduresSchemaVersion;
		int iSprocsVersionMajor = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Major : 0);
		int iSprocsVersionMinor = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Minor : 0);
		int iSprocsVersionBuild = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Build : 0);
		int iSprocsVersionRevision = ((!(storedProceduresSchemaVersion == null)) ? storedProceduresSchemaVersion.Revision : 0);
		SPSite sPSite = null;
		bool flag3 = true;
		string bstrSiteSchemaVersion = ((15 != param.CompatibilityLevel) ? SPConstant.WSSv4StartSchemaVersion.ToString() : SPConstant.WSSv5StartSchemaVersion.ToString());
		try
		{
			try
			{
				SPSiteSubscription siteSubscription = param.SiteSubscription;
				string text = string.Empty;
				string text2 = string.Empty;
				HttpContext current = HttpContext.Current;
				if (current != null)
				{
					SPWeb sPWeb = SPControl.TryGetContextWeb(current);
					if (sPWeb != null && sPWeb.PublicPropertiesInited && sPWeb.CurrentUser != null)
					{
						text = sPWeb.CurrentUser.Name;
						text2 = sPWeb.CurrentUser.LoginName;
					}
				}
				else
				{
					WindowsIdentity current2 = WindowsIdentity.GetCurrent();
					if (current2 != null)
					{
						text = current2.Name;
						text2 = current2.Name;
					}
				}
				StringBuilder stringBuilder = new StringBuilder();
				string text3 = text;
				text3 = text3.Replace(";", "%3B");
				stringBuilder.Append("Requestor Login: ");
				stringBuilder.Append(text3);
				text3 = text2;
				text3 = text3.Replace(";", "%3B");
				stringBuilder.Append("; Requestor ID: ");
				stringBuilder.Append(text3);
				text3 = ((param.OwnerName == null) ? param.OwnerLogin : param.OwnerName);
				text3 = text3.Replace(";", "%3B");
				stringBuilder.Append("; Admin Login: ");
				stringBuilder.Append(text3);
				text3 = param.OwnerLogin;
				text3 = text3.Replace(";", "%3B");
				stringBuilder.Append("; Admin ID: ");
				stringBuilder.Append(text3);
				text3 = strFullUrl;
				text3 = text3.Replace(";", "%3B");
				stringBuilder.Append("; Site URL: ");
				stringBuilder.Append(text3);
				if (siteSubscription != null)
				{
					stringBuilder.Append("; Tenant ID: ");
					stringBuilder.Append(siteSubscription.Id.Id);
				}
				ULSEvent.eventWSS_AuditSiteCollectionCreated.Send(stringBuilder.ToString());
				if (param.SecondaryContactName != null && param.SecondaryContactLogin != null)
				{
					stringBuilder = new StringBuilder();
					text3 = text;
					text3 = text3.Replace(";", "%3B");
					stringBuilder.Append("Requestor Login: ");
					stringBuilder.Append(text3);
					text3 = text2;
					text3 = text3.Replace(";", "%3B");
					stringBuilder.Append("; Requestor ID: ");
					stringBuilder.Append(text3);
					text3 = param.SecondaryContactName;
					text3 = text3.Replace(";", "%3B");
					stringBuilder.Append("; Admin Login: ");
					stringBuilder.Append(text3);
					text3 = param.SecondaryContactLogin;
					text3 = text3.Replace(";", "%3B");
					stringBuilder.Append("; Admin ID: ");
					stringBuilder.Append(text3);
					text3 = strFullUrl;
					text3 = text3.Replace(";", "%3B");
					stringBuilder.Append("; Site URL: ");
					stringBuilder.Append(text3);
					if (siteSubscription != null)
					{
						stringBuilder.Append("; Tenant ID: ");
						stringBuilder.Append(siteSubscription.Id.Id);
					}
					ULSEvent.eventWSS_AuditSiteCollectionCreated.Send(stringBuilder.ToString());
				}
			}
			catch (Exception)
			{
			}
			SPFeatureActivationContext.Current.Clear();
			if (param.CreatingSiteMaster)
			{
				SPFeatureActivationContext.Current.ActivationPhase = SPFeatureActivationPhase.CreatingSiteMaster;
				SPFeatureActivationContext.Current.SiteMasterId = guid;
			}
			string denyPermMaskGroupId = param.DenyPermMaskGroupId;
			if (!flag2)
			{
				sPRequest.CreateSite(WebApplication.Id, strFullUrl, 0, guid, sPContentDatabase.Id, (param.SiteSubscription != null) ? param.SiteSubscription.Id.Id : Guid.Empty, sPContentDatabase.Server, sPContentDatabase.Name, sPContentDatabase.Username, sPContentDatabase.Password, param.Title, param.Description, param.LCID, param.OwnerLogin, userKey, param.OwnerName, param.OwnerEmail, param.SecondaryContactLogin, userKey2, param.SecondaryContactName, param.SecondaryContactEmail, flag, param.UseHostHeaderAsSiteName, iDatabaseVersionMajor, iDatabaseVersionMinor, iDatabaseVersionBuild, iDatabaseVersionRevision, iSprocsVersionMajor, iSprocsVersionMinor, iSprocsVersionBuild, iSprocsVersionRevision, bstrSiteSchemaVersion, param.EffectiveCreateFromSiteMaster, denyPermMaskGroupId);
				if (!param.UseHostHeaderAsSiteName && WebApplication.AlternateUrls[uri] == null)
				{
					WebApplication.AlternateUrls.Add(new SPAlternateUrl(uri, SPUrlZone.Default));
				}
			}
			else
			{
				sPRequest.SscCreateSite(WebApplication.Id, param.SSCRootWebUrl, strFullUrl, 0, guid, sPContentDatabase.Id, (param.SiteSubscription != null) ? param.SiteSubscription.Id.Id : Guid.Empty, sPContentDatabase.Server, sPContentDatabase.Name, sPContentDatabase.Username, sPContentDatabase.Password, param.Title, param.Description, param.LCID, param.OwnerLogin, userKey, param.OwnerName, param.OwnerEmail, param.SecondaryContactLogin, userKey2, param.SecondaryContactName, param.SecondaryContactEmail, flag, param.UseHostHeaderAsSiteName, iDatabaseVersionMajor, iDatabaseVersionMinor, iDatabaseVersionBuild, iDatabaseVersionRevision, iSprocsVersionMajor, iSprocsVersionMinor, iSprocsVersionBuild, iSprocsVersionRevision, bstrSiteSchemaVersion, param.EffectiveCreateFromSiteMaster, denyPermMaskGroupId);
			}
			if (param.EffectiveCreateFromSiteMaster)
			{
				sPContentDatabase.SiteMasterManager.CopySiteFromSiteMaster(strFullUrl, guid, param);
			}
			sPSite = new SPSite(WebApplication.Farm, fullUri, contextSite: false);
			try
			{
				if (sPSite.HostHeaderIsSiteName)
				{
					SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(uri);
					sPSite.SetHostHeaderSiteScheme(uriScheme, requireFarmAdmin: false);
				}
				if (string.IsNullOrEmpty(param.QuotaTemplate))
				{
					param.QuotaTemplate = WebApplication.DefaultQuotaTemplate;
				}
				SPQuota sPQuota = WebApplication.WebService.QuotaTemplates[param.QuotaTemplate];
				if (!flag2)
				{
					sPSite.Quota = sPQuota;
					sPSite.AdministratorOperationMode = true;
				}
				else
				{
					if (sPQuota == null)
					{
						sPQuota = new SPQuota(sPSite);
						sPQuota.InitializeFromClone(null);
					}
					sPSite.ApplyQuotaForSSC(sPQuota);
				}
				sPSite.SetRequest(sPRequest);
				if (param.ShareByEmailEnabled && !sPSite.ShareByEmailEnabled)
				{
					sPSite.ShareByEmailEnabled = true;
				}
				if (param.SiteSubscription != null && !param.EffectiveCreateFromSiteMaster)
				{
					param.SiteSubscription.Add(sPSite);
				}
				if (!param.EffectiveCreateFromSiteMaster && !string.IsNullOrEmpty(param.WebTemplate))
				{
					SPWeb sPWeb2 = null;
					object value = SPThreadContext.Items[SPConstants.CachedProvisioningSPSite];
					try
					{
						if (SPFarm.Joined)
						{
							using SPSite sPSite2 = new SPSite(sPSite.ID, sPSite.SystemAccount.UserToken);
							using SPWeb sPWeb3 = new SPWeb(sPSite2, strFullUrl, bExactWebUrl: true, sPSite2.Request);
							try
							{
								string loginName = sPSite.RootWeb.CurrentUser.LoginName;
								sPSite.RootWeb.Close();
								SPUser sPUser = sPWeb3.SiteUsers[loginName];
								if ((sPSite2.Owner == null || sPUser.ID != sPSite2.Owner.ID) && (sPSite2.SecondaryContact == null || sPUser.ID != sPSite2.SecondaryContact.ID))
								{
									sPWeb3.SiteUsers.Remove(loginName);
								}
							}
							catch (SPException)
							{
							}
							sPWeb3.ApplyWebTemplate(param.WebTemplate);
						}
						else
						{
							sPWeb2 = new SPWeb(sPSite, strFullUrl, bExactWebUrl: true, sPRequest);
							SPThreadContext.Items[SPConstants.CachedProvisioningSPSite] = sPSite;
							sPWeb2.ApplyWebTemplate(param.WebTemplate);
						}
					}
					catch (Exception ex4)
					{
						ULS.SendTraceTag(1664694071u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Exception attempting to ApplyWebTemplate to SPSite {0}:\n{1}\nAttempting to delete the site collection.", strFullUrl, ex4.ToString());
						throw;
					}
					finally
					{
						SPThreadContext.Items[SPConstants.CachedProvisioningSPSite] = value;
						sPWeb2?.Dispose();
					}
				}
				if (!param.EffectiveCreateFromSiteMaster)
				{
					sPSite.NeedsUpgradeFalse();
					if (sPSite.CompatibilityLevel < 15)
					{
						sPSite.UpgradeManager.NeedsUpgradeFalsePreviousVersion(sPSite.RootWeb);
					}
					else
					{
						sPSite.UpgradeManager.NeedsUpgradeFalse(sPSite.RootWeb);
					}
				}
			}
			catch (Exception ex5)
			{
				ULS.SendTraceTag(1636499u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Exception attempting to Create Site SPSite {0}:\n{1}\nAttempting to delete the site collection.", strFullUrl, ex5.ToString());
				try
				{
					sPSite.Delete();
					flag3 = false;
				}
				catch (Exception ex6)
				{
					ULS.SendTraceTag(1664694072u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Exception attempting to delete SPSite {0} after ApplyWebTemplate failure:\n{1}\n", strFullUrl, ex6.ToString());
				}
				throw;
			}
		}
		catch (Exception ex7)
		{
			ULSEvent.eventWSSCreateSiteFailed.Send(siteUrl, ex7.Message);
			if (flag3)
			{
				if (sPContentDatabase != null)
				{
					sPContentDatabase.ForceDeleteSite(guid, gradualDelete: false, restorable: false);
				}
				else
				{
					WebApplication.ConfigurationDatabase.RemoveSite(guid);
				}
			}
			throw;
		}
		if (isWindowsAccount || isWindowsAccount2)
		{
			if (isWindowsAccount)
			{
				sPSite.Owner.SyncInfoFromActiveDirectoryToListItem();
			}
			if (isWindowsAccount2 && sPSite.SecondaryContact != null)
			{
				sPSite.SecondaryContact.SyncInfoFromActiveDirectoryToListItem();
			}
		}
		if (sPSite.HostHeaderIsSiteName && SPWebService.ContentService.RequestRoutingMode == SPRequestRoutingMode.HostHeaderSiteBasedMultiUrl)
		{
			SetUrlsForSiteCollection(sPSite);
		}
		SPExecutionTimeCounter monitor = sPMonitoredScope.GetMonitor<SPExecutionTimeCounter>();
		SPSqlQueryCounter monitor2 = sPMonitoredScope.GetMonitor<SPSqlQueryCounter>();
		ULS.SendTraceTag(3781462u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "Site created in {0} msecs using {1} queries. Url [{2}] FromMaster [{3}] Template [{4}] Language [{5}] CompatibilityLevel [{6}]", (monitor != null) ? monitor.Value.ToString() : "N/A", (monitor2 != null) ? monitor2.Value.ToString() : "N/A", strFullUrl, param.EffectiveCreateFromSiteMaster.ToString(), param.WebTemplate, param.LCID, param.CompatibilityLevel);
		return sPSite;
	}

	private SPPrincipalInfo GetSPPrincipalInfoFromContext(string loginName, Uri contextUri, ref bool isWindowsAccount, ref string userKey)
	{
		if (string.IsNullOrEmpty(loginName))
		{
			ULS.SendTraceTag(6907871u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "[GetSPPrincipalInfoFromContext] The provided loginName is null or empty. Returning null.", loginName);
			return null;
		}
		ULS.SendTraceTag(6907872u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "[GetSPPrincipalInfoFromContext] Trying to resolve principal => LoginName: [{0}]. Context: [{1}].", loginName, contextUri);
		SPPrincipalInfo sPPrincipalInfo = null;
		using (CreateClaimOperationContextScopeOrDefault(contextUri))
		{
			sPPrincipalInfo = Microsoft.SharePoint.Utilities.SPUtility.ResolvePrincipal(WebApplication, null, loginName, SPPrincipalType.User | SPPrincipalType.SecurityGroup, SPPrincipalSource.Windows, inputIsEmailOnly: false);
			if (sPPrincipalInfo != null)
			{
				isWindowsAccount = true;
			}
			else
			{
				sPPrincipalInfo = Microsoft.SharePoint.Utilities.SPUtility.ResolvePrincipal(WebApplication, null, loginName, SPPrincipalType.User | SPPrincipalType.SecurityGroup, SPPrincipalSource.MembershipProvider, inputIsEmailOnly: false);
				if (sPPrincipalInfo == null)
				{
					throw new SPException(SPResource.GetString("CannotFindUser"));
				}
			}
			if (WebApplication.UseClaimsAuthentication)
			{
				userKey = Microsoft.SharePoint.Utilities.SPUtility.GetFullUserKeyFromFullName(sPPrincipalInfo.LoginName);
			}
		}
		return sPPrincipalInfo;
	}

	private SPClaimsOperationContextScope CreateClaimOperationContextScopeOrDefault(Uri requestUrl)
	{
		SPClaimsOperationContextScope result = null;
		try
		{
			if (!SPClaimProviderManager.IsPassContextUriToClaimProviderFlightEnabled)
			{
				ULS.SendTraceTag(4486035u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Verbose, "Not creating SPClaimsOperationContext since ContextUriInClaimProviders feature is not enabled");
			}
			else if (SPClaimsOperationContext.Current != null)
			{
				ULS.SendTraceTag(4486036u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Not creating SPClaimsOperationContext since there is one on the thread already. Uri: '{0}'", SPClaimsOperationContext.Current.Uri);
			}
			else if (null == requestUrl)
			{
				ULS.SendTraceTag(4486037u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Not creating SPClaimsOperationContext since requestUrl is null");
			}
			else
			{
				ULS.SendTraceTag(4486038u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Medium, "Creating SPClaimsOperationContext using url: '{0}'", requestUrl);
				result = new SPClaimsOperationContextScope(SPClaimsOperationContext.Create(requestUrl));
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4486039u, ULSCat.msoulscat_WSS_ClaimsAuthentication, ULSTraceLevel.Unexpected, "Couldn't create claims operation. Exception: {0}", ex);
		}
		return result;
	}

	private void SetUrlsForSiteCollection(SPSite site)
	{
		Uri uri = new Uri(site.Url);
		Uri uri2 = SPAlternateUrl.Canonicalize(uri);
		if (uri2.Equals(uri))
		{
			return;
		}
		SPSite sPSite = new SPSite(WebApplication.Farm, uri2, contextSite: false);
		List<SPSiteUrl> urls = sPSite.GetUrls();
		string pathAndQuery = uri.PathAndQuery;
		foreach (SPSiteUrl item in urls)
		{
			if (!uri2.Equals(item.Url))
			{
				Uri uri3 = new Uri(item.Url, pathAndQuery);
				ULS.SendTraceTag(1716513u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Setting url {0} for the newly created site", uri3);
				site.SetManagedPathUrl(uri3, item.Zone);
			}
		}
	}

	/// <summary>Creates a backup file for the site collection located at the specified URL.</summary>
	/// <param name="strSiteUrl">A string that contains the URL of the site collection object for which to create a backup.</param>
	/// <param name="strFilename">A string that contains the name of the backup file.</param>
	/// <param name="bOverwrite">true if any other backup file for the site collection object should be overwritten; otherwise, false.</param>
	public void Backup(string strSiteUrl, string strFilename, bool bOverwrite)
	{
		Backup(strSiteUrl, strFilename, bOverwrite, readOnlyMode: false, hadWriteLock: false, keepAbsId: false);
	}

	internal void Backup(string strSiteUrl, string strFilename, bool bOverwrite, bool readOnlyMode, bool hadWriteLock, bool keepAbsId)
	{
		using (SPMonitoredScopeFactory.Create(1664316002u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.Medium, "Site Backup", SPFlexibleMonitoredScope.SPMonitoredScopeOutputFlags.ULS, new SPExecutionTimeCounter(300000u)))
		{
			ValidateFileName(strFilename, bOverwrite);
			strSiteUrl = strSiteUrl.TrimEnd('/');
			Uri responseUri = WebApplication.GetResponseUri(m_Zone, strSiteUrl);
			string text = responseUri.ToString();
			ValidateSiteUrl(responseUri);
			SPSite sPSite = null;
			try
			{
				sPSite = (IsAttached ? new SPSite(text) : this[strSiteUrl]);
				Uri uri = new Uri(sPSite.Url);
				Uri uri2 = responseUri;
				if (uri.AbsolutePath != uri2.AbsolutePath)
				{
					throw new SPException(SPResource.GetString("BadBackupSiteUrl"));
				}
				ULSEvent.eventULS7942.Send(SPResource.GetString("StartSCBackupMessage", text, WindowsIdentity.GetCurrent().Name, strFilename));
				bool isADMode = false;
				if (IsAttached)
				{
					isADMode = WebApplication.Farm.Services.GetValue<SPWebService>().CreateActiveDirectoryAccounts;
				}
				sPSite.Backup(strFilename, bOverwrite, isADMode, readOnlyMode, hadWriteLock, keepAbsId);
				ULSEvent.eventULS7943.Send(SPResource.GetString("CompletedSCBackupMessage", text, WindowsIdentity.GetCurrent().Name, strFilename));
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(5293894u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.High, "Error backing up site {0}. {1}", strSiteUrl, ex);
				throw;
			}
			finally
			{
				sPSite?.Close();
			}
		}
	}

	/// <summary>Restores the specified <see cref="T:Microsoft.SharePoint.SPSite" /> object to the collection.</summary>
	/// <param name="strSiteUrl">A string that contains the URL to which to restore the site collection.</param>
	/// <param name="strFilename">A string that contains the name of the backup file.</param>
	/// <param name="bOverwrite">true if the site collection object should be overwritten; otherwise, false.</param>
	public void Restore(string strSiteUrl, string strFilename, bool bOverwrite)
	{
		Restore(strSiteUrl, strFilename, bOverwrite, hostHeaderAsSiteName: false);
	}

	/// <summary>Restores the specified <see cref="T:Microsoft.SharePoint.SPSite" /> object to the collection and specifies whether to use the host header as the name of the site collection.</summary>
	/// <param name="strSiteUrl">A string that contains the URL to which to restore the site collection.</param>
	/// <param name="strFilename">A string that contains the name of the backup file.</param>
	/// <param name="bOverwrite">true if the site collection object should be overwritten; otherwise, false.</param>
	/// <param name="hostHeaderAsSiteName">true if the host header should be used as  the site collection name; otherwise, false.</param>
	public void Restore(string strSiteUrl, string strFilename, bool bOverwrite, bool hostHeaderAsSiteName)
	{
		Restore(strSiteUrl, strFilename, bOverwrite, bGradualDelete: false, hostHeaderAsSiteName);
	}

	internal void Restore(string strSiteUrl, string strFilename, bool bOverwrite, bool bGradualDelete, bool hostHeaderAsSiteName)
	{
		Restore(strSiteUrl, strFilename, bOverwrite, bGradualDelete, hostHeaderAsSiteName, preserveSiteId: false);
	}

	internal void Restore(string strSiteUrl, string strFilename, bool bOverwrite, bool bGradualDelete, bool hostHeaderAsSiteName, bool preserveSiteId)
	{
		using (SPMonitoredScopeFactory.Create(1697985328u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.Medium, "Site Restore", SPFlexibleMonitoredScope.SPMonitoredScopeOutputFlags.ULS, new SPExecutionTimeCounter(300000u)))
		{
			bool flag = false;
			if (!SPFarm.CheckFlag(ServerDebugFlags.DisableSiteRestoreAsDeleted))
			{
				try
				{
					RestoreWithDeleteSupport(strSiteUrl, strFilename, bOverwrite, bGradualDelete, hostHeaderAsSiteName, preserveSiteId);
				}
				catch (InvalidOperationException)
				{
					flag = true;
				}
			}
			else
			{
				flag = true;
			}
			if (flag)
			{
				RestoreOLD(strSiteUrl, strFilename, bOverwrite, bGradualDelete, hostHeaderAsSiteName, preserveSiteId);
			}
		}
	}

	private void RestoreOLD(string strSiteUrl, string strFilename, bool bOverwrite, bool bGradualDelete, bool hostHeaderAsSiteName, bool preserveSiteId)
	{
		VerifyAttachState();
		VerifyCurrentUserIsAdministrator();
		ValidateSiteUrlEx(WebApplication, m_Zone, ref strSiteUrl, hostHeaderAsSiteName, out var fullUri, out var strFullUrl);
		bool flag = true;
		SPSite sPSite = null;
		try
		{
			sPSite = new SPSite(strFullUrl);
		}
		catch (FileNotFoundException)
		{
			flag = false;
		}
		VerifyHostHeader(flag, sPSite, hostHeaderAsSiteName, strSiteUrl);
		if (flag && sPSite != null)
		{
			bool flag2 = false;
			if (hostHeaderAsSiteName)
			{
				flag2 = !new Uri(strSiteUrl).Equals(sPSite.Url);
			}
			else if (!Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(sPSite.ServerRelativeUrl, strSiteUrl))
			{
				flag2 = true;
			}
			if (flag2)
			{
				throw new SPException(SPResource.GetString("BadBackupSiteUrl"));
			}
		}
		VerifySiteNotAlreadyInUse(flag, bOverwrite, strFullUrl);
		string @string = SPResource.GetString("StartSCRestoreMessage", strFullUrl, WindowsIdentity.GetCurrent().Name, strFilename);
		string string2 = SPResource.GetString("CompletedSCRestoreMessage", strFullUrl, WindowsIdentity.GetCurrent().Name, strFilename);
		ULSEvent.eventULS7944.Send(@string);
		Guid guid;
		Guid guid2;
		using (BinaryReader binaryReader = new BinaryReader(File.OpenRead(strFilename)))
		{
			guid = new Guid(binaryReader.ReadBytes(16));
			guid2 = new Guid(binaryReader.ReadBytes(16));
		}
		if (preserveSiteId)
		{
			if (flag)
			{
				throw new SPException(SPResource.GetString("UrlAlreadyExistsRestoreSite", strFullUrl));
			}
			ValidatePreserveSiteId(guid);
		}
		SPContentDatabase sPContentDatabase = null;
		if (Scope.ContentDatabase == m_Scope)
		{
			sPContentDatabase = m_Database;
		}
		SPWebApplication webApplication = WebApplication;
		SPContentDatabase databaseTheSiteWillBeDeletedFrom = null;
		if (bOverwrite && sPSite != null && (sPSite.ID == guid || sPSite.RootWeb.ID == guid2))
		{
			databaseTheSiteWillBeDeletedFrom = sPSite.ContentDatabase;
			ULS.SendTraceTag(5293895u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.Verbose, "Site {0} already exists and and found on database {1}", sPSite.Url, sPSite.ContentDatabase.Name);
		}
		if ((bGradualDelete || (bOverwrite && sPSite != null)) && null == sPContentDatabase)
		{
			SPSiteCreationParameters siteCreationParameters = SPSiteCreationParameters.Create(WebApplication, new Uri(strFullUrl), hostHeaderAsSiteName, null);
			sPContentDatabase = webApplication.ContentDatabases.FindBestContentDatabaseForSiteCreation(siteCreationParameters, guid, guid2, (m_Scope == Scope.ContentDatabase) ? m_Database : null, databaseTheSiteWillBeDeletedFrom);
		}
		if (bOverwrite && sPSite != null)
		{
			try
			{
				SPSiteAdministration sPSiteAdministration = new SPSiteAdministration(sPSite);
				sPSiteAdministration.Delete(deleteADAccounts: false, bGradualDelete);
			}
			catch (FileNotFoundException)
			{
			}
			catch (DirectoryNotFoundException)
			{
			}
		}
		if (sPContentDatabase == null)
		{
			SPSiteCreationParameters siteCreationParameters2 = SPSiteCreationParameters.Create(WebApplication, new Uri(strFullUrl), hostHeaderAsSiteName, null);
			sPContentDatabase = webApplication.ContentDatabases.FindBestContentDatabaseForSiteCreation(siteCreationParameters2, guid, guid2, (m_Scope == Scope.ContentDatabase) ? m_Database : null, null);
		}
		Guid empty = Guid.Empty;
		empty = ((!preserveSiteId) ? webApplication.ConfigurationDatabase.CreateSite(webApplication, sPContentDatabase, strSiteUrl, hostHeaderAsSiteName) : webApplication.ConfigurationDatabase.CreateSite(webApplication, sPContentDatabase, strSiteUrl, hostHeaderAsSiteName, guid));
		try
		{
			SPSite newSite = new SPSite(empty);
			try
			{
				ULS.SendTraceTag(5293896u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "Site collection id: {0} is being restored into database {1}", new object[2] { newSite.ID, sPContentDatabase.Name }));
				newSite.RestoreOLD(strFilename, webApplication.Farm.Services.GetValue<SPWebService>().CreateActiveDirectoryAccounts, out var readOnlyMode, out var hadWriteLock);
				sPContentDatabase.RestoreSiteMap(WebApplication, resyncMode: true, empty);
				if (hostHeaderAsSiteName)
				{
					string authority = fullUri.Authority;
					sPContentDatabase.RenameHostHeaderSite(empty, authority);
					SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(fullUri);
					newSite.SetHostHeaderSiteScheme(uriScheme, requireFarmAdmin: true);
				}
				if (readOnlyMode)
				{
					newSite.MaintenanceMode = false;
					if (hadWriteLock)
					{
						newSite.WriteLocked = true;
					}
					else
					{
						newSite.WriteLocked = false;
					}
				}
				LogSiteRestoreToChangeLog(newSite);
				sPContentDatabase.DatabaseExtensions.ExecuteForAllExtensions(delegate(SPContentDatabaseExtension extension)
				{
					extension.PostSiteRestore(newSite);
				});
			}
			finally
			{
				if (newSite != null)
				{
					((IDisposable)newSite).Dispose();
				}
			}
		}
		catch (Exception)
		{
			if (sPContentDatabase != null)
			{
				webApplication.ConfigurationDatabase.RemoveSite(empty, sPContentDatabase.Id);
			}
			else
			{
				webApplication.ConfigurationDatabase.RemoveSite(empty);
			}
			throw;
		}
		ULSEvent.eventULS7945.Send(string2);
		SPBackupRestoreSettings restoreSettings = SPBackupRestoreSettings.GetRestoreSettings(strFilename, bOverwrite ? "overwrite" : "new");
		restoreSettings.BackupMethod = SPBackupMethodType.Full;
		SPRestoreEventArgs e = new SPRestoreEventArgs(SPRestoreType.SiteCollection, restoreSettings);
		e.SiteCollectionUrl = fullUri.OriginalString;
		WebApplication.Farm.FireRestoreCompleteEvent(this, e);
	}

	private void RestoreWithDeleteSupport(string strSiteUrl, string strFilename, bool bOverwrite, bool bGradualDelete, bool hostHeaderAsSiteName, bool preserveSiteId)
	{
		VerifyAttachState();
		VerifyCurrentUserIsAdministrator();
		ValidateSiteUrlEx(WebApplication, m_Zone, ref strSiteUrl, hostHeaderAsSiteName, out var fullUri, out var strFullUrl);
		SPContentDatabase sPContentDatabase = null;
		SPSite sPSite = null;
		bool flag = true;
		try
		{
			sPSite = new SPSite(strFullUrl);
		}
		catch (FileNotFoundException)
		{
			flag = false;
		}
		VerifyHostHeader(flag, sPSite, hostHeaderAsSiteName, strSiteUrl);
		if (flag && sPSite != null)
		{
			bool flag2 = false;
			if (hostHeaderAsSiteName)
			{
				flag2 = !new Uri(strSiteUrl).Equals(sPSite.Url);
			}
			else if (!Microsoft.SharePoint.Utilities.SPUtility.StsCompareStrings(sPSite.ServerRelativeUrl, strSiteUrl))
			{
				flag2 = true;
			}
			if (flag2)
			{
				throw new SPException(SPResource.GetString("BadBackupSiteUrl"));
			}
		}
		VerifySiteNotAlreadyInUse(flag, bOverwrite, strFullUrl);
		ULSEvent.eventULS7944.Send(SPResource.GetString("StartSCRestoreMessage", strFullUrl, WindowsIdentity.GetCurrent().Name, strFilename));
		Guid guid;
		Guid guid2;
		using (BinaryReader binaryReader = new BinaryReader(File.OpenRead(strFilename)))
		{
			guid = new Guid(binaryReader.ReadBytes(16));
			guid2 = new Guid(binaryReader.ReadBytes(16));
		}
		if (preserveSiteId)
		{
			if (flag)
			{
				throw new SPException(SPResource.GetString("UrlAlreadyExistsRestoreSite", strFullUrl));
			}
			ValidatePreserveSiteId(guid);
		}
		if (Scope.ContentDatabase == m_Scope)
		{
			sPContentDatabase = m_Database;
		}
		SPContentDatabase databaseTheSiteWillBeDeletedFrom = null;
		if (bOverwrite && sPSite != null && (sPSite.ID == guid || sPSite.RootWeb.ID == guid2))
		{
			databaseTheSiteWillBeDeletedFrom = sPSite.ContentDatabase;
			ULS.SendTraceTag(1697985328u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.Verbose, "Site {0} already exists and was found on database {1}", sPSite.Url, sPSite.ContentDatabase.Name);
		}
		if ((bGradualDelete || (bOverwrite && sPSite != null)) && null == sPContentDatabase)
		{
			SPSiteCreationParameters siteCreationParameters = SPSiteCreationParameters.Create(WebApplication, new Uri(strFullUrl), hostHeaderAsSiteName, null);
			sPContentDatabase = WebApplication.ContentDatabases.FindBestContentDatabaseForSiteCreation(siteCreationParameters, guid, guid2, (m_Scope == Scope.ContentDatabase) ? m_Database : null, databaseTheSiteWillBeDeletedFrom);
		}
		if (bOverwrite && sPSite != null)
		{
			try
			{
				using (new GrantSiteAdminInScope(sPSite))
				{
					sPSite.Delete(deleteADAccounts: false, bGradualDelete);
				}
			}
			catch (FileNotFoundException)
			{
			}
			catch (DirectoryNotFoundException)
			{
			}
		}
		if (sPContentDatabase == null)
		{
			SPSiteCreationParameters siteCreationParameters2 = SPSiteCreationParameters.Create(WebApplication, new Uri(strFullUrl), hostHeaderAsSiteName, null);
			sPContentDatabase = WebApplication.ContentDatabases.FindBestContentDatabaseForSiteCreation(siteCreationParameters2, guid, guid2, (m_Scope == Scope.ContentDatabase) ? m_Database : null, null);
		}
		if (!sPContentDatabase.SupportsRestoreSiteAsDeleted)
		{
			throw new InvalidOperationException("Database needs to be upgraded");
		}
		Guid guid3 = (preserveSiteId ? guid : Guid.NewGuid());
		try
		{
			ULS.SendTraceTag(1664316002u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.Verbose, string.Format(CultureInfo.InvariantCulture, "SPSite [Url={0}][ID={1}] is being restored into database {1}.", new object[3] { strSiteUrl, guid3, sPContentDatabase.Name }));
			SPDeletedSite.AddToSiteDeletionQueue(sPContentDatabase, guid3, 2, bLogChange: false, bDeleteIsForMigration: true);
			SPSite.RestoreAsDeleted(strFilename, sPContentDatabase, guid3, fullUri.LocalPath, fullUri.ToString(), hostHeaderAsSiteName, WebApplication.WebService.CreateActiveDirectoryAccounts, out var readOnlyMode, out var hadWriteLock);
			SPDeletedSite.RemoveSiteFromDeletionQueue(sPContentDatabase, guid3);
			sPContentDatabase.RestoreSiteMap(WebApplication, resyncMode: false, guid3);
			SPSite newSite = new SPSite(guid3);
			try
			{
				using (new GrantSiteAdminInScope(newSite))
				{
					LogSiteRestoreToChangeLog(newSite);
					sPContentDatabase.LogChange(guid3, SPChangeCollection.SPChangeTypeSQL.Add, SPChangeCollection.SPChangeObjectType.Site);
					new SPEmailMap().RefreshEmailEnabledListsForSite(newSite);
					newSite.EnsureUrlsAfterSiteCollectionRestore();
					if ((newSite.Flags & SPSite.BitField.tenantAdministrationSite) != 0 && newSite.SiteSubscription != null)
					{
						SPTenantAdmin.SetTenantAdministrationSiteId(newSite.SiteSubscription, newSite.ID);
					}
					if (hostHeaderAsSiteName)
					{
						string authority = fullUri.Authority;
						sPContentDatabase.RenameHostHeaderSite(guid3, authority);
						SPHostHeaderSiteUriScheme uriScheme = SPHostHeaderSiteUri.SchemeFromUri(fullUri);
						newSite.SetHostHeaderSiteScheme(uriScheme, requireFarmAdmin: true);
					}
					if (readOnlyMode)
					{
						newSite.MaintenanceMode = false;
						if (hadWriteLock)
						{
							newSite.WriteLocked = true;
						}
						else
						{
							newSite.WriteLocked = false;
						}
					}
					sPContentDatabase.DatabaseExtensions.ExecuteForAllExtensions(delegate(SPContentDatabaseExtension extension)
					{
						extension.PostSiteRestore(newSite);
					});
				}
			}
			finally
			{
				if (newSite != null)
				{
					((IDisposable)newSite).Dispose();
				}
			}
		}
		catch (Exception ex4)
		{
			ULS.SendTraceTag(5293897u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Could not restore SPSite [Url={0}][ID={1}] from {2} with Preserve = {3}. {4}", strSiteUrl, guid3, strFilename, preserveSiteId, ex4));
			try
			{
				if (sPContentDatabase != null)
				{
					WebApplication.ConfigurationDatabase.RemoveSite(guid3, sPContentDatabase.Id);
				}
				else
				{
					WebApplication.ConfigurationDatabase.RemoveSite(guid3);
				}
				if (sPContentDatabase != null)
				{
					sPContentDatabase.ForceDeleteSite(guid3, gradualDelete: true, restorable: false, updateSiteMap: false, deleteIsForMigration: true);
				}
			}
			catch (Exception ex5)
			{
				ULS.SendTraceTag(5293898u, ULSCat.msoulscat_WSS_Backup_Restore, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Could not delete SPSite {0} due to failed restore. {1}", new object[2] { strSiteUrl, ex5 }));
			}
			throw;
		}
		ULSEvent.eventULS7945.Send(SPResource.GetString("CompletedSCRestoreMessage", strFullUrl, WindowsIdentity.GetCurrent().Name, strFilename));
		SPBackupRestoreSettings restoreSettings = SPBackupRestoreSettings.GetRestoreSettings(strFilename, bOverwrite ? "overwrite" : "new");
		restoreSettings.BackupMethod = SPBackupMethodType.Full;
		SPRestoreEventArgs e = new SPRestoreEventArgs(SPRestoreType.SiteCollection, restoreSettings);
		e.SiteCollectionUrl = fullUri.OriginalString;
		WebApplication.Farm.FireRestoreCompleteEvent(this, e);
	}

	internal static void ValidatePreserveSiteId(Guid siteId)
	{
		SPSiteCache.ClearLookupIdCacheEntry(siteId);
		try
		{
			using SPSite sPSite = new SPSite(siteId);
			throw new SPException(SPResource.GetString("AlreadyInUseRestoreSiteId", sPSite.Url));
		}
		catch (FileNotFoundException)
		{
		}
		SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(SPFarm.Local);
		if (sPWebServiceCollection == null)
		{
			return;
		}
		SPWebApplicationCollection sPWebApplicationCollection = null;
		foreach (SPWebService item in sPWebServiceCollection)
		{
			sPWebApplicationCollection = item.WebApplications;
			if (sPWebApplicationCollection == null)
			{
				continue;
			}
			foreach (SPWebApplication item2 in sPWebApplicationCollection)
			{
				SPDeletedSiteCollection deletedSites = item2.GetDeletedSites(siteId);
				if (deletedSites != null && deletedSites.Count > 0)
				{
					throw new SPException(SPResource.GetString("SiteFoundAsDeleted", siteId));
				}
			}
		}
	}

	private void LogSiteRestoreToChangeLog(SPSite site)
	{
		using (new GrantSiteAdminInScope(site))
		{
			site.LogChange(SPChangeCollection.SPChangeTypeSQL.Restore, SPChangeCollection.SPChangeObjectType.Site);
			foreach (SPWeb allWeb in site.AllWebs)
			{
				site.LogChange(SPChangeCollection.SPChangeTypeSQL.Restore, SPChangeCollection.SPChangeObjectType.Web, allWeb, null);
				foreach (SPList list in allWeb.Lists)
				{
					site.LogChange(SPChangeCollection.SPChangeTypeSQL.Restore, SPChangeCollection.SPChangeObjectType.List, allWeb, list);
				}
				allWeb.Close();
			}
		}
	}

	/// <summary>Deletes the specified <see cref="T:Microsoft.SharePoint.SPSite" /> object from the collection.</summary>
	/// <param name="strSiteUrl">A string that contains the URL of the site.</param>
	public void Delete(string strSiteUrl)
	{
		Delete(strSiteUrl, bDeleteADAccounts: false, bGradualDelete: false);
	}

	/// <summary>Deletes the specified <see cref="T:Microsoft.SharePoint.SPSite" /> object from the collection with the option of deleting Active Directory Domain Services accounts that were created for this site collection.</summary>
	/// <param name="strSiteUrl">A string that contains the URL of the site.</param>
	/// <param name="bDeleteADAccounts">true if Active Directory Domain Services accounts should be deleted; otherwise, false.</param>
	public void Delete(string strSiteUrl, bool bDeleteADAccounts)
	{
		Delete(strSiteUrl, bDeleteADAccounts, bGradualDelete: false);
	}

	public void Delete(string strSiteUrl, bool bDeleteADAccounts, bool bGradualDelete)
	{
		VerifyAttachState();
		Uri responseUri = WebApplication.GetResponseUri(SPUrlZone.Default, strSiteUrl);
		ValidateSiteUrl(responseUri);
		string text = responseUri.ToString();
		text = text.TrimEnd('/');
		using (SPRequest sPRequest = SPFarm.Request)
		{
			if (bGradualDelete)
			{
				sPRequest.LogHelper(SPREQUEST_LOGHELPER_ENUM.SPREQUEST_LOGHELPER_LOG, 7, "Scheduling top level site at " + text + " for deletion.");
			}
			else
			{
				sPRequest.LogHelper(SPREQUEST_LOGHELPER_ENUM.SPREQUEST_LOGHELPER_LOG, 7, "Deleting top level site at " + text + ".");
			}
		}
		this[text]?.Delete(bDeleteADAccounts, bGradualDelete);
	}

	private void EnsureSiteCollection()
	{
		if (SPGlobal.IsSPO)
		{
			SPSecurity.BlockNonadministrativeCallers();
		}
		if (!m_bInited)
		{
			ULS.SendTraceTag(879716464u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.High, "Enumerating all sites in {0}.", (m_Scope == Scope.ContentDatabase) ? m_Database.ToString() : m_Application.ToString());
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium))
			{
				ULS.SendTraceTag(879716465u, ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium, "Site Enumeration Stack: {0}", Microsoft.SharePoint.Utilities.SPUtility.StackTraceString(ULSCat.msoulscat_WSS_Database, ULSTraceLevel.Medium));
			}
			if (IsAttached)
			{
				EnsureAttachedSiteCollection();
			}
			else
			{
				EnsureUnattachedSiteCollection();
			}
		}
	}

	private void EnsureAttachedSiteCollection()
	{
		if (m_bInited)
		{
			return;
		}
		SPPersistedObject sPPersistedObject = null;
		switch (m_Scope)
		{
		case Scope.WebApplication:
			sPPersistedObject = m_Application;
			break;
		case Scope.ContentDatabase:
			sPPersistedObject = m_Database;
			break;
		}
		SPSiteLookupProvider siteLookupProvider = sPPersistedObject.ConfigurationDatabase.SiteLookupProvider;
		SPConfigurationDatabaseSiteLookupProvider sPConfigurationDatabaseSiteLookupProvider = siteLookupProvider as SPConfigurationDatabaseSiteLookupProvider;
		SPSiteMapDatabaseSiteLookupProvider sPSiteMapDatabaseSiteLookupProvider = siteLookupProvider as SPSiteMapDatabaseSiteLookupProvider;
		if (sPConfigurationDatabaseSiteLookupProvider == null && sPSiteMapDatabaseSiteLookupProvider == null)
		{
			if (m_Scope == Scope.ContentDatabase)
			{
				m_Names = siteLookupProvider.GetSiteNames(m_Database);
			}
			else
			{
				m_Names = siteLookupProvider.GetSiteNames(m_Application);
			}
		}
		else if (sPConfigurationDatabaseSiteLookupProvider != null)
		{
			m_Names = sPConfigurationDatabaseSiteLookupProvider.GetSiteNames(sPPersistedObject, m_Scope, m_CollectionType);
		}
		else if (sPSiteMapDatabaseSiteLookupProvider != null)
		{
			m_Names = sPSiteMapDatabaseSiteLookupProvider.GetSiteNames(sPPersistedObject, m_Scope, m_CollectionType);
		}
		m_bInited = true;
	}

	private void EnsureUnattachedSiteCollection()
	{
		if (m_bInited)
		{
			return;
		}
		m_Names = new List<string>();
		new List<string>();
		using SqlCommand sqlCommand = new SqlCommand(SPUnattachedDatabaseUtility.PopulateSiteCollection);
		sqlCommand.CommandType = CommandType.Text;
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@RETURN_VALUE", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.ReturnValue;
		SqlSession sqlSession = m_Database.SqlSession;
		using (SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection))
		{
			while (sqlDataReader.Read())
			{
				string item = sqlDataReader.GetString(0);
				m_Names.Add(item);
			}
		}
		if ((int)sqlParameter.Value == 0)
		{
			m_bInited = true;
			m_bInited = true;
			return;
		}
		throw new InvalidOperationException();
	}

	internal static void ValidateFileName(string filename, bool overwrite)
	{
		string text = Path.GetDirectoryName(filename);
		if (string.IsNullOrEmpty(text))
		{
			text = Directory.GetCurrentDirectory();
			filename = text + "\\" + filename;
		}
		if (File.Exists(filename) && !overwrite)
		{
			throw new SPException(SPResource.GetString("BackupFileAlreadyExistsStsadm", filename));
		}
		if (Directory.Exists(filename))
		{
			throw new SPException(SPResource.GetString("BackupFileIsExistingDirectory", filename));
		}
		if (!Directory.Exists(text) || (text.Length == 2 && text.EndsWith(":", StringComparison.CurrentCulture)))
		{
			throw new SPException(SPResource.GetString("BackupDirEmpty"));
		}
		try
		{
			using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
			{
				DirectoryInfo directoryInfo = new DirectoryInfo(text);
				directoryInfo.GetFiles();
			}
		}
		catch (Exception ex)
		{
			throw new SPException(ex.Message);
		}
	}

	internal static void ValidateSiteUrl(Uri strFullUrl)
	{
		string text = HttpUtility.UrlDecode(strFullUrl.AbsolutePath);
		if (SPGlobal.ContainReservedWebNames(text))
		{
			throw new SPException(SPResource.GetString("ContainsReservedName", text));
		}
		if (SPConstants.SiteNameMaxLength < text.Length)
		{
			throw new SPException(SPResource.GetString("NameTooLong", text, SPConstants.SiteNameMaxLength));
		}
	}

	IEnumerator<SPSite> IEnumerable<SPSite>.GetEnumerator()
	{
		return GetTypedEnumerator<SPSite>();
	}

	private void VerifyAttachState()
	{
		if (!IsAttached)
		{
			throw new NotSupportedException();
		}
	}

	private void VerifyCurrentUserIsAdministrator()
	{
		if (!WebApplication.Farm.CurrentUserIsAdministrator())
		{
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
	}

	private void VerifySiteNotAlreadyInUse(bool siteAlreadyExists, bool bOverwrite, string strSiteUrl)
	{
		if (siteAlreadyExists && !bOverwrite)
		{
			throw new SPException(SPResource.GetString("AlreadyInUseRestoreSiteUrl", strSiteUrl));
		}
	}

	internal static void VerifyHostHeader(bool siteAlreadyExists, SPSite site, bool hostHeaderAsSiteName, string strSiteUrl)
	{
		if (siteAlreadyExists && site.HostHeaderIsSiteName && !hostHeaderAsSiteName)
		{
			throw new SPException(SPResource.GetString("HostHeaderNotSpecifiedSiteUrl", strSiteUrl));
		}
	}

	public SPContentDatabase GetContentDatabaseForSiteCreation(SPSiteSubscription siteSubscription, bool useHostHeaderAsSiteName, Uri siteUri)
	{
		SPContentDatabase sPContentDatabase = null;
		if (Scope.ContentDatabase == m_Scope)
		{
			return m_Database;
		}
		SPSiteCreationParameters siteCreationParameters = SPSiteCreationParameters.Create(WebApplication, siteUri, useHostHeaderAsSiteName, siteSubscription);
		return WebApplication.ContentDatabases.FindBestContentDatabaseForSiteCreation(siteCreationParameters);
	}
}
