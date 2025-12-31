using System;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Contains properties for asynchronous list item event handlers, and serves as a base class for Before synchronous event handlers.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPItemEventProperties : SPEventPropertiesBase, IDisposable
{
	[NonSerialized]
	private NotificationParser m_notificationParser;

	[NonSerialized]
	private ItemEventReceiverParams m_itemEventParams;

	[NonSerialized]
	private SPEventContext m_eventContext;

	private bool m_versionless;

	private string m_userDisplayName;

	private string m_userLoginName;

	private string m_webAbsUrl;

	private string m_webRelUrl;

	private string m_listTitle;

	private Guid m_listId;

	private int m_listItemId;

	private Guid m_listItemGuid;

	private SPEventReceiverListItemVersionType m_listItemVersionType;

	private int m_listItemVersion;

	private string m_beforeUrl;

	private string m_afterUrl;

	private byte[] m_externalNotificationMessage;

	private bool m_restrictedList;

	private SPItemEventDataCollection m_beforeProperties;

	private SPItemEventDataCollection m_afterProperties;

	[NonSerialized]
	private SPSite m_site;

	[NonSerialized]
	private bool m_siteCreatedByThis;

	[NonSerialized]
	private SPWeb m_web;

	[NonSerialized]
	private SPList m_list;

	[NonSerialized]
	private SPListItem m_listItem;

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.Administration.SPUrlZone" />.</returns>
	public SPUrlZone Zone
	{
		get
		{
			if (m_site != null)
			{
				return m_site.Zone;
			}
			return SPUrlZone.Default;
		}
	}

	public bool Versionless => m_versionless;

	internal bool IsRestrictedList => m_restrictedList;

	/// <summary>Gets the display name of the user whose action caused the event to occur.</summary>
	/// <returns>A string that contains the name of the user.</returns>
	public string UserDisplayName
	{
		get
		{
			if (m_userDisplayName == null && base.MarshalOnDemand)
			{
				m_userDisplayName = m_itemEventParams.bstrUserDisplayName;
			}
			return m_userDisplayName;
		}
	}

	/// <summary>Gets the user name of the user whose action caused the event to occur.</summary>
	/// <returns>A string that contains the user name, in other words, the domain name and user alias (DOMAIN\alias).</returns>
	public string UserLoginName
	{
		get
		{
			if (m_userLoginName == null && base.MarshalOnDemand)
			{
				m_userLoginName = m_itemEventParams.bstrUserLoginName;
			}
			return m_userLoginName;
		}
	}

	public bool IsBackgroundSave
	{
		get
		{
			object obj = BeforeProperties["vti_backgroundsave"];
			if (obj == null || (int)obj == 0)
			{
				return false;
			}
			return true;
		}
	}

	/// <summary>Gets the integer ID of the user whose action caused the event to occur.</summary>
	/// <returns>A 32-bit integer that identifies the user.</returns>
	public int CurrentUserId => m_itemEventParams.currentUserId;

	/// <summary>Gets the server-relative URL of the Web site in which the event occurred.</summary>
	/// <returns>A string that contains the server-relative URL of the Web site, for example, /Site_Name.</returns>
	public string RelativeWebUrl
	{
		get
		{
			if (m_webRelUrl == null && base.MarshalOnDemand)
			{
				m_webRelUrl = m_itemEventParams.bstrRelWebUrl;
			}
			return m_webRelUrl;
		}
	}

	/// <summary>Gets the absolute URL of the site in which the list item event occurs.</summary>
	/// <returns>A string that contains the URL.</returns>
	public string WebUrl
	{
		get
		{
			if (m_webAbsUrl == null && base.MarshalOnDemand)
			{
				m_webAbsUrl = m_itemEventParams.bstrAbsWebUrl;
			}
			return m_webAbsUrl;
		}
	}

	/// <summary>Gets the title of the list in which the event occurred.</summary>
	/// <returns>A string that contains the title of the list.</returns>
	public string ListTitle
	{
		get
		{
			if (m_listTitle == null && base.MarshalOnDemand)
			{
				m_listTitle = m_itemEventParams.bstrListTitle;
			}
			return m_listTitle;
		}
	}

	/// <summary>Gets the ID of the list in which the event occurred.</summary>
	/// <returns>A GUID that identifies the list.</returns>
	public Guid ListId => m_listId;

	/// <summary>Gets the ID of the list item to which the event occurred.</summary>
	/// <returns>A 32-bit integer that identifies the list item.</returns>
	public int ListItemId => m_listItemId;

	public Guid ListItemUniqueId
	{
		get
		{
			if (m_listItemGuid == Guid.Empty && ListItem != null)
			{
				m_listItemGuid = ListItem.UniqueId;
			}
			return m_listItemGuid;
		}
	}

	public SPEventReceiverListItemVersionType ListItemVersionType => m_listItemVersionType;

	public int ListItemVersion
	{
		get
		{
			if (ListItemVersionType != SPEventReceiverListItemVersionType.SpecificVersion)
			{
				string message = SPResource.GetString(CultureInfo.CurrentUICulture, "EventReceiverListItemVersionTypeInvalid");
				throw new InvalidOperationException(message);
			}
			return m_listItemVersion;
		}
	}

	public SPSite Site
	{
		get
		{
			OpenSite();
			return m_site;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPWeb" />.</returns>
	public SPWeb Web
	{
		get
		{
			if (m_web == null)
			{
				m_web = OpenWeb();
			}
			return m_web;
		}
	}

	internal bool HasClosedWeb
	{
		get
		{
			if (m_web != null)
			{
				return m_web.IsClosed;
			}
			return false;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPList" />.</returns>
	public SPList List
	{
		get
		{
			if (m_list == null && ListId != Guid.Empty && Web != null)
			{
				SPListCollection lists = Web.Lists;
				m_list = lists[ListId];
			}
			return m_list;
		}
	}

	/// <returns>Returns <see cref="T:Microsoft.SharePoint.SPListItem" />.</returns>
	public SPListItem ListItem
	{
		get
		{
			if (m_listItem == null)
			{
				try
				{
					string empty = string.Empty;
					int listItemId = ListItemId;
					if (listItemId != 0 && listItemId != -1 && !List.HasExternalDataSource)
					{
						empty = ListItemId.ToString(CultureInfo.InvariantCulture);
						if (Web != null)
						{
							m_listItem = List.GetItemById(empty, listItemId, null, cacheRowsetAndId: false, null);
						}
					}
					else if (m_externalNotificationMessage != null && List.HasExternalDataSource)
					{
						EnsureNotificationParser();
						SPListDataSource dataSource = List.DataSource;
						IEntityInstance changedEntityInstance = m_notificationParser.ChangedEntityInstance;
						if (changedEntityInstance != null)
						{
							SPListItemCollection itemcoll = new SPListItemCollection(List, new SPQuery());
							m_listItem = dataSource.GetListItemByEntityInstance(itemcoll, changedEntityInstance);
						}
					}
				}
				catch (ArgumentException)
				{
					ULS.SendTraceTag(947483193u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Medium, "Event ListItem throws an argument exception on web url {0} and item id {1}", WebUrl, ListItemId);
					m_listItem = null;
				}
				catch (SPException ex2)
				{
					ULS.SendTraceTag(947483233u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Medium, "Event ListItem throws an exception on web url {0} and item id {1}. {2}.", WebUrl, ListItemId, ex2.Message);
					m_listItem = null;
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(1343701u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Medium, "Event ListItem throws an exception on web url {0} and item id {1}. {2}.", WebUrl, ListItemId, ex3.ToString());
					throw;
				}
			}
			return m_listItem;
		}
	}

	public ReadOnlyCollection<byte> ExternalNotificationMessage
	{
		get
		{
			if (m_externalNotificationMessage == null)
			{
				return null;
			}
			return new ReadOnlyCollection<byte>(m_externalNotificationMessage);
		}
	}

	/// <summary>Gets the URL of the item before the event occurred.</summary>
	/// <returns>A string that contains the URL of the item before the event occurred.</returns>
	public string BeforeUrl
	{
		get
		{
			if (m_beforeUrl == null && base.MarshalOnDemand)
			{
				m_beforeUrl = m_itemEventParams.bstrUrlPre;
			}
			return m_beforeUrl;
		}
	}

	/// <summary>Gets the URL of the item after the event occurred.</summary>
	/// <returns>A string that contains the URL of the item after the event occurred.</returns>
	public string AfterUrl
	{
		get
		{
			if (m_afterUrl == null && base.MarshalOnDemand)
			{
				m_afterUrl = m_itemEventParams.bstrUrlPost;
			}
			return m_afterUrl;
		}
	}

	/// <summary>Gets the context of the item event.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPEventContext" /> object that represents the context of the item event.</returns>
	public SPEventContext Context => m_eventContext;

	/// <summary>Gets a hash table of properties consisting of string/value pairs that correspond to fields in the <see cref="T:Microsoft.SharePoint.SPItem" /> object before the event occurred.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPItemEventDataCollection" /> object that represents the properties of the item before the event occurred.</returns>
	public SPItemEventDataCollection BeforeProperties
	{
		get
		{
			if (m_beforeProperties == null)
			{
				SetBeforeProperties(marshalOnDemand: true);
			}
			return m_beforeProperties;
		}
	}

	/// <summary>Gets a hash table of properties consisting of string/value pairs that correspond to fields in the <see cref="T:Microsoft.SharePoint.SPItem" /> object after the event occurred.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPItemEventDataCollection" /> object that represents the properties of the item after the event occurred.</returns>
	public SPItemEventDataCollection AfterProperties
	{
		get
		{
			if (m_afterProperties == null)
			{
				SetAfterProperties(marshalOnDemand: true);
			}
			return m_afterProperties;
		}
	}

	private bool AllowChanges
	{
		get
		{
			switch (base.EventType)
			{
			case SPEventReceiverType.ItemAdding:
			case SPEventReceiverType.ItemUpdating:
				return true;
			default:
				return false;
			}
		}
	}

	public string FileSystemObjectTypePropertyName => SPEventManager.FileSystemObjectTypePropertyName;

	internal NameValueCollection ExternalNotificationHeaders { get; set; }

	internal SPItemEventProperties(byte[] userToken, ItemEventReceiverParams itemEventParams, bool marshalOnDemand)
		: base(marshalOnDemand)
	{
		m_itemEventParams = itemEventParams;
		base.EventType = (SPEventReceiverType)itemEventParams.eventType;
		m_versionless = ((itemEventParams.bVersionless != 0) ? true : false);
		m_restrictedList = ((itemEventParams.bRestrictedList != 0) ? true : false);
		base.SiteId = itemEventParams.guidSiteId;
		m_listId = itemEventParams.guidListId;
		m_listItemId = itemEventParams.iListItemId;
		m_listItemGuid = itemEventParams.guidItemId;
		m_listItemVersionType = (SPEventReceiverListItemVersionType)itemEventParams.listItemVersionType;
		m_listItemVersion = itemEventParams.iListItemVersion;
		SetUserTokens(userToken);
		base.MarshalOnDemand = marshalOnDemand;
		if (!base.MarshalOnDemand)
		{
			MarshalItemEventData();
		}
	}

	internal SPItemEventProperties(SPSite site)
		: base(marshalOnDemand: false)
	{
		if (site == null)
		{
			throw new ArgumentNullException();
		}
		m_site = site;
		base.SiteId = site.ID;
		m_siteCreatedByThis = false;
		base.EventType = SPEventReceiverType.ContextEvent;
		SetUserTokens();
	}

	private void MarshalItemEventData()
	{
		m_userDisplayName = m_itemEventParams.bstrUserDisplayName;
		m_userLoginName = m_itemEventParams.bstrUserLoginName;
		m_webAbsUrl = m_itemEventParams.bstrAbsWebUrl;
		m_webRelUrl = m_itemEventParams.bstrRelWebUrl;
		m_listTitle = m_itemEventParams.bstrListTitle;
		m_beforeUrl = m_itemEventParams.bstrUrlPre;
		m_afterUrl = m_itemEventParams.bstrUrlPost;
		SetBeforeProperties(marshalOnDemand: false);
		SetAfterProperties(marshalOnDemand: false);
	}

	internal override void MarshalData()
	{
		MarshalItemEventData();
	}

	public SPSite OpenSite()
	{
		if (m_site == null && WebUrl != null)
		{
			if (base.EventUserToken != null)
			{
				m_site = new SPSite(WebUrl, base.EventUserToken);
			}
			else
			{
				m_site = new SPSite(WebUrl);
			}
			m_siteCreatedByThis = true;
		}
		return m_site;
	}

	/// <summary>Returns the site in which the event occurred.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</returns>
	public SPWeb OpenWeb()
	{
		OpenSite();
		if (m_site != null)
		{
			return m_site.OpenWeb(RelativeWebUrl);
		}
		return null;
	}

	public void SetDoNotTrimVersions()
	{
		if (SPEventReceiverType.ItemUpdating == base.EventType)
		{
			AfterProperties["vti_donottrimversions"] = 1;
			return;
		}
		throw new InvalidOperationException();
	}

	public void SetForceCreateDocumentVersion()
	{
		if (SPEventReceiverType.ItemUpdating == base.EventType && List is SPDocumentLibrary)
		{
			AfterProperties["vti_forcecreatedocumentversion"] = 1;
		}
	}

	internal void SetReceiverContext(SPEventContext context)
	{
		m_eventContext = context;
	}

	private void SetBeforeProperties(bool marshalOnDemand)
	{
		m_beforeProperties = new SPItemEventDataCollection(m_itemEventParams.varPropertiesPre, marshalOnDemand, allowChanges: false);
	}

	private void SetAfterProperties(bool marshalOnDemand)
	{
		m_afterProperties = new SPItemEventDataCollection(m_itemEventParams.varPropertiesPost, marshalOnDemand, AllowChanges);
	}

	internal object[,] ArrayOfChangedProperties()
	{
		if (m_afterProperties != null)
		{
			return m_afterProperties.GetChangedProperties();
		}
		return null;
	}

	/// <summary>Releases all unmanaged resources used by the site collection object in which the event occurred.</summary>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		try
		{
			InvalidateWeb();
			if (m_site != null && m_siteCreatedByThis)
			{
				string output = string.Format(CultureInfo.InvariantCulture, "SPItemEventReceiverProperies disposes m_site (Allocation Id = {0}).", new object[1] { m_site.Request.m_AllocationId });
				ULS.SendTraceTag(1593499u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Verbose, output);
				m_site.Dispose();
				m_site = null;
				m_siteCreatedByThis = false;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684484719u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Medium, ex.Message);
		}
	}

	public void InvalidateWeb()
	{
		InvalidateListItem();
		m_list = null;
		if (m_web != null)
		{
			m_web.Dispose();
			m_web = null;
		}
	}

	public void InvalidateListItem()
	{
		m_listItem = null;
	}

	internal void SetExternalNotificationMessage(byte[] notificationMessage)
	{
		m_externalNotificationMessage = notificationMessage;
	}

	private void EnsureNotificationParser()
	{
		if (m_notificationParser == null)
		{
			SPList list = List;
			SPListDataSource dataSource = list.DataSource;
			NotificationParser notificationParser = NotificationParserFactory.GetNotificationParser(dataSource.Entity, dataSource.LobSystemInstance, ExternalNotificationHeaders, m_externalNotificationMessage);
			m_notificationParser = notificationParser;
		}
	}
}
