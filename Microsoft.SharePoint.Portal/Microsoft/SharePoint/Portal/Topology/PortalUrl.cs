using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class PortalUrl : TopologyObjectBase
{
	internal SPAlternateUrlCollection AlternateUrlCollection => (SPAlternateUrlCollection)PersistedObject;

	/// <summary>Obsolete.</summary>
	public string Name
	{
		get
		{
			return AlternateUrlCollection.Name;
		}
		set
		{
			AlternateUrlCollection.Name = value;
			IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="zone"></param>
	public Uri this[PortalZone zone]
	{
		get
		{
			return AlternateUrlCollection.GetResponseUrl((SPUrlZone)zone, withFallback: false)?.Uri;
		}
		set
		{
			if (zone == PortalZone.NoZone && null == value)
			{
				throw new ArgumentNullException("value");
			}
			if (null != value)
			{
				if (value.Segments.Length > 1)
				{
					throw new UriFormatException("Uri has too many segments.");
				}
				string leftPart = value.GetLeftPart(UriPartial.Authority);
				if (leftPart != null && leftPart.Length > 256)
				{
					throw new UriFormatException("Uri length should not exceed 256");
				}
				SPAlternateUrl responseUrl = new SPAlternateUrl(value, (SPUrlZone)zone);
				AlternateUrlCollection.SetResponseUrl(responseUrl);
			}
			else
			{
				AlternateUrlCollection.UnsetResponseUrl((SPUrlZone)zone);
			}
			IsDirty = true;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="name"></param>
	/// <param name="defaultUrl"></param>
	public PortalUrl(string name, Uri defaultUrl)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (defaultUrl == null)
		{
			throw new ArgumentNullException("defaultUrl");
		}
		if (defaultUrl.Segments.Length > 1)
		{
			throw new UriFormatException("Uri has too many segments.");
		}
		string leftPart = defaultUrl.GetLeftPart(UriPartial.Authority);
		if (leftPart != null && leftPart.Length > 256)
		{
			throw new UriFormatException("Uri length should not exceed 256");
		}
		SPAlternateUrl responseUrl = new SPAlternateUrl(defaultUrl, SPUrlZone.Default);
		SPAlternateUrlCollection sPAlternateUrlCollection = new SPAlternateUrlCollection(name, SPFarm.Local);
		try
		{
			sPAlternateUrlCollection.SetResponseUrl(responseUrl);
		}
		catch (InvalidOperationException innerException)
		{
			throw new DuplicatePortalUrlException(PortalZone.NoZone, defaultUrl, innerException);
		}
		Initialize(sPAlternateUrlCollection);
	}

	/// <summary>Obsolete.</summary>
	/// <param name="portalUrlId"></param>
	/// <param name="name"></param>
	/// <param name="defaultUrl"></param>
	protected internal PortalUrl(Guid portalUrlId, string name, Uri defaultUrl)
	{
		if (portalUrlId == Guid.Empty)
		{
			throw new ArgumentNullException("portalUrlId");
		}
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (defaultUrl == null)
		{
			throw new ArgumentNullException("defaultUrl");
		}
		SPAlternateUrl responseUrl = new SPAlternateUrl(defaultUrl, SPUrlZone.Default);
		SPAlternateUrlCollection sPAlternateUrlCollection = new SPAlternateUrlCollection(name, SPFarm.Local);
		sPAlternateUrlCollection.Id = portalUrlId;
		sPAlternateUrlCollection.SetResponseUrl(responseUrl);
		Initialize(sPAlternateUrlCollection);
	}

	internal PortalUrl(TopologyManager tm, SPAlternateUrlCollection alternateUrlCollection)
		: base(tm)
	{
		Initialize(alternateUrlCollection);
	}
}
