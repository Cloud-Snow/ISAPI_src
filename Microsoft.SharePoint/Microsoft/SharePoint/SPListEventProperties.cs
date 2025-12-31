using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Contains properties for list events.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPListEventProperties : SPEventPropertiesBase, IDisposable
{
	[NonSerialized]
	private ListEventReceiverParams m_listEventParams;

	private string m_userDisplayName;

	private string m_userLoginName;

	private string m_webUrl;

	private Guid m_webId;

	private string m_listTitle;

	private Guid m_listId;

	private string m_fieldXml;

	private string m_fieldName;

	[NonSerialized]
	private SPSite m_site;

	[NonSerialized]
	private SPWeb m_web;

	[NonSerialized]
	private SPList m_list;

	[NonSerialized]
	private SPField m_field;

	private int m_templateId;

	private Guid m_featureId = Guid.Empty;

	/// <summary>Gets a reference to the Web site that contains the list that is affected by the event.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the Web site.</returns>
	public SPWeb Web
	{
		get
		{
			if (m_web == null && WebUrl != null)
			{
				if (m_site == null)
				{
					m_site = new SPSite(WebUrl);
				}
				m_web = m_site.OpenWeb();
			}
			return m_web;
		}
	}

	/// <summary>Gets a reference to the list that is affected by the event.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPList" /> object that represents the list.</returns>
	public SPList List
	{
		get
		{
			if (m_list == null && Web != null && base.EventType != SPEventReceiverType.ListAdding && base.EventType != SPEventReceiverType.ListDeleted)
			{
				if (ListId != Guid.Empty)
				{
					m_list = Web.Lists[ListId];
				}
				else
				{
					m_list = Web.Lists[ListTitle];
				}
			}
			return m_list;
		}
	}

	/// <summary>Gets the field that is affected by adding, removing, or updating a field in the list.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPField" /> object that represents the field.</returns>
	public SPField Field
	{
		get
		{
			if (m_field == null && List != null && FieldName != null)
			{
				m_field = List.Fields.GetFieldByInternalName(FieldName);
			}
			return m_field;
		}
	}

	/// <summary>Gets the display name of the user whose action caused the event.</summary>
	/// <returns>A string that contains the display name of the user.</returns>
	public string UserDisplayName
	{
		get
		{
			if (m_userDisplayName == null && base.MarshalOnDemand)
			{
				m_userDisplayName = m_listEventParams.bstrUserDisplayName;
			}
			return m_userDisplayName;
		}
	}

	/// <summary>Gets the user name of the user whose action caused the event.</summary>
	/// <returns>A string that contains the user name, or Domain\Alias, of the user.</returns>
	public string UserLoginName
	{
		get
		{
			if (m_userLoginName == null && base.MarshalOnDemand)
			{
				m_userLoginName = m_listEventParams.bstrUserLoginName;
			}
			return m_userLoginName;
		}
	}

	/// <summary>Gets the URL of the Web site in which the event occurred.</summary>
	/// <returns>A string that contains the URL of the Web site.</returns>
	public string WebUrl
	{
		get
		{
			if (m_webUrl == null && base.MarshalOnDemand)
			{
				m_webUrl = m_listEventParams.bstrWebUrl;
			}
			return m_webUrl;
		}
	}

	/// <summary>Gets the GUID of the Web site that contains the list that is affected by the event.</summary>
	/// <returns>A GUID that identifies the Web site.</returns>
	public Guid WebId => m_webId;

	/// <summary>Gets the title of the list that is affected by the event.</summary>
	/// <returns>A string that contains the title of the list.</returns>
	public string ListTitle
	{
		get
		{
			if (m_listTitle == null && base.MarshalOnDemand)
			{
				m_listTitle = m_listEventParams.bstrListTitle;
			}
			return m_listTitle;
		}
	}

	/// <summary>Gets the GUID of the list affected by the event.</summary>
	/// <returns>A GUID that identifies the list.</returns>
	public Guid ListId => m_listId;

	/// <summary>Gets the XML definition of the field that is affected by adding, removing, or updating a field in the list.</summary>
	/// <returns>A string that contains the XML definition.</returns>
	public string FieldXml
	{
		get
		{
			if (m_fieldXml == null && base.MarshalOnDemand)
			{
				m_fieldXml = m_listEventParams.bstrFieldXml;
			}
			return m_fieldXml;
		}
	}

	/// <summary>Gets the name of the field that is affected by adding, removing, or updating a field in the list.</summary>
	/// <returns>A string that contains the name of the field.</returns>
	public string FieldName
	{
		get
		{
			if (m_fieldName == null && base.MarshalOnDemand)
			{
				m_fieldName = m_listEventParams.bstrFieldName;
			}
			return m_fieldName;
		}
	}

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	public int TemplateId => m_templateId;

	/// <returns>Returns <see cref="T:System.Guid" />.</returns>
	public Guid FeatureId => m_featureId;

	internal SPListEventProperties(byte[] userToken, ListEventReceiverParams listEventParams, bool marshalOnDemand)
		: base(marshalOnDemand)
	{
		m_listEventParams = listEventParams;
		base.EventType = (SPEventReceiverType)listEventParams.eventType;
		m_userDisplayName = null;
		m_userLoginName = null;
		base.SiteId = listEventParams.guidSiteId;
		m_webUrl = null;
		m_webId = listEventParams.guidWebId;
		m_listTitle = null;
		m_listId = listEventParams.guidListId;
		m_fieldXml = null;
		m_fieldName = null;
		m_templateId = listEventParams.iTemplateId;
		m_featureId = listEventParams.guidFeatureId;
		base.Status = SPEventReceiverStatus.Continue;
		base.ErrorMessage = null;
		m_web = null;
		m_list = null;
		SetUserTokens(userToken);
		if (!base.MarshalOnDemand)
		{
			MarshalListEventProperties();
		}
	}

	private void MarshalListEventProperties()
	{
		m_userDisplayName = m_listEventParams.bstrUserDisplayName;
		m_userLoginName = m_listEventParams.bstrUserLoginName;
		m_webUrl = m_listEventParams.bstrWebUrl;
		m_listTitle = m_listEventParams.bstrListTitle;
		m_fieldXml = m_listEventParams.bstrFieldXml;
		m_fieldName = m_listEventParams.bstrFieldName;
	}

	internal override void MarshalData()
	{
		MarshalListEventProperties();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		try
		{
			InvalidateWeb();
			if (m_site != null)
			{
				string output = string.Format(CultureInfo.InvariantCulture, "SPListEventReceiverProperies disposes m_site (Allocation Id = {0}).", new object[1] { m_site.Request.m_AllocationId });
				ULS.SendTraceTag(1593500u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Verbose, output);
				m_site.Dispose();
				m_site = null;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684484720u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Medium, ex.Message);
		}
	}

	public void InvalidateWeb()
	{
		InvalidateList();
		if (m_web != null)
		{
			m_web.Dispose();
			m_web = null;
		}
	}

	public void InvalidateList()
	{
		m_field = null;
		m_list = null;
	}
}
