using System;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

[ClientCallableType(ServerTypeId = "43647532-53C0-489A-A800-B51F5A3804A2", Name = "SharingLinkInfo", ValueObject = true)]
public class SharingLinkInfo
{
	private SharingLinkKind m_linkKind;

	private DateTime? m_expirationDateTime;

	private string m_url;

	private bool m_isActive;

	[ClientCallableProperty(SetProperty = false)]
	public SharingLinkKind LinkKind
	{
		get
		{
			return m_linkKind;
		}
		set
		{
			m_linkKind = value;
		}
	}

	public DateTime? ExpirationDateTime
	{
		get
		{
			return m_expirationDateTime;
		}
		set
		{
			m_expirationDateTime = ((value.HasValue && value < DateTime.MaxValue) ? value : ((DateTime?)null));
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	public string Url
	{
		get
		{
			return m_url;
		}
		set
		{
			m_url = value;
		}
	}

	[ClientCallableProperty(SetProperty = false)]
	public bool IsActive
	{
		get
		{
			return m_isActive;
		}
		set
		{
			m_isActive = value;
		}
	}

	public SharingLinkInfo()
	{
		m_isActive = true;
	}

	public SharingLinkInfo(SharingLinkKind linkKind)
		: this()
	{
		m_linkKind = linkKind;
	}

	public SharingLinkInfo(SharingLinkKind linkKind, DateTime? expirationDateTime)
		: this(linkKind)
	{
		m_expirationDateTime = ((expirationDateTime.HasValue && expirationDateTime < DateTime.MaxValue) ? expirationDateTime : ((DateTime?)null));
	}

	public SharingLinkInfo(SharingLinkKind linkKind, DateTime? expirationDateTime, string url, bool isActive)
		: this(linkKind, expirationDateTime)
	{
		m_url = url;
		m_isActive = isActive;
	}
}
