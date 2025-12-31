using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Contains properties for Web site events.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPWebEventProperties : SPEventPropertiesBase, IDisposable
{
	[NonSerialized]
	private WebEventReceiverParams m_webEventParams;

	private string m_userDisplayName;

	private string m_userLoginName;

	private string m_fullUrl;

	private string m_serverRelativeUrl;

	private Guid m_parentWebId;

	private Guid m_webId;

	private string m_newServerRelativeUrl;

	[NonSerialized]
	private SPSite m_site;

	[NonSerialized]
	private SPWeb m_web;

	/// <summary>Gets the Web site for which the event occurred.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the site.</returns>
	public SPWeb Web
	{
		get
		{
			string text = ((SPEventReceiverType.WebMoved == base.EventType) ? NewServerRelativeUrl : ServerRelativeUrl);
			if (m_web == null && text != null && Site != null)
			{
				m_web = Site.OpenWeb(text);
			}
			return m_web;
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
				m_userDisplayName = m_webEventParams.bstrUserDisplayName;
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
				m_userLoginName = m_webEventParams.bstrUserLoginName;
			}
			return m_userLoginName;
		}
	}

	/// <summary>Gets the absolute URL of the Web site for which the event occurs.</summary>
	/// <returns>A string that contains the absolute URL.</returns>
	public string FullUrl
	{
		get
		{
			if (m_fullUrl == null && base.MarshalOnDemand)
			{
				m_fullUrl = m_webEventParams.bstrFullUrl;
			}
			return m_fullUrl;
		}
	}

	/// <summary>Gets a server-relative URL that represents the address of the Web site before it was moved, or gets the current server-relative URL if a Web site is renamed.</summary>
	/// <returns>A string that contains the server-relative URL of the Web site.</returns>
	public string ServerRelativeUrl
	{
		get
		{
			if (m_serverRelativeUrl == null && base.MarshalOnDemand)
			{
				m_serverRelativeUrl = m_webEventParams.bstrServerRelativeUrl;
			}
			return m_serverRelativeUrl;
		}
	}

	/// <returns>Returns <see cref="T:System.Guid" />.</returns>
	public Guid ParentWebId => m_parentWebId;

	/// <summary>Gets the ID of the Web site for which the event occurred.</summary>
	/// <returns>A GUID that identifies the Web site.</returns>
	public Guid WebId => m_webId;

	/// <summary>Gets a server-relative URL that represents the address of the Web site after it has been moved.</summary>
	/// <returns>A string that contains the server-relative URL of the Web site.</returns>
	public string NewServerRelativeUrl
	{
		get
		{
			if (m_newServerRelativeUrl == null && base.MarshalOnDemand)
			{
				m_newServerRelativeUrl = m_webEventParams.bstrNewServerRelativeUrl;
			}
			return m_newServerRelativeUrl;
		}
	}

	private SPSite Site
	{
		get
		{
			if (m_site == null)
			{
				m_site = new SPSite(FullUrl);
			}
			return m_site;
		}
	}

	internal SPWebEventProperties(byte[] userToken, WebEventReceiverParams webEventParams, bool marshalOnDemand)
		: base(marshalOnDemand)
	{
		m_webEventParams = webEventParams;
		base.EventType = (SPEventReceiverType)webEventParams.eventType;
		base.SiteId = webEventParams.guidSiteId;
		if (base.EventType == SPEventReceiverType.WebAdding)
		{
			m_parentWebId = webEventParams.guidWebId;
			m_webId = Guid.Empty;
		}
		else
		{
			m_parentWebId = Guid.Empty;
			m_webId = webEventParams.guidWebId;
		}
		SetUserTokens(userToken);
		if (!base.MarshalOnDemand)
		{
			MarshalWebEventProperties();
		}
	}

	private void MarshalWebEventProperties()
	{
		m_userDisplayName = m_webEventParams.bstrUserDisplayName;
		m_userLoginName = m_webEventParams.bstrUserLoginName;
		m_fullUrl = m_webEventParams.bstrFullUrl;
		m_serverRelativeUrl = m_webEventParams.bstrServerRelativeUrl;
		m_newServerRelativeUrl = m_webEventParams.bstrNewServerRelativeUrl;
	}

	internal override void MarshalData()
	{
		MarshalWebEventProperties();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public void Dispose()
	{
		try
		{
			InvalidateWeb();
			if (m_site != null)
			{
				string output = string.Format(CultureInfo.InvariantCulture, "SPWebEventReceiverProperies disposes m_site (Allocation Id = {0}).", new object[1] { m_site.Request.m_AllocationId });
				ULS.SendTraceTag(1593501u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Verbose, output);
				m_site.Dispose();
				m_site = null;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684484721u, ULSCat.msoulscat_WSS_DevEvents, ULSTraceLevel.Medium, ex.Message);
		}
	}

	public void InvalidateWeb()
	{
		if (m_web != null)
		{
			m_web.Dispose();
			m_web = null;
		}
	}
}
