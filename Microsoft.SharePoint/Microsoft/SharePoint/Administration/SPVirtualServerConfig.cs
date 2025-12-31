using System;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Obsolete. Use the <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> class or the <see cref="T:Microsoft.SharePoint.Administration.SPIisSettings" /> class instead. (In Windows SharePoint Services 2.0, the SPVirtualServerConfig class represented the configuration settings for a virtual server, and is maintained for backward compatibility.)</summary>
[Obsolete("Use SPWebApplication or SPIisSettings instead.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPVirtualServerConfig
{
	private class SPVirtualServerPropertyBagger : SPWebApplicationPropertyBagger
	{
		public SPVirtualServerPropertyBagger(SPVirtualServerConfig config)
			: base(config.GetApplication())
		{
		}

		protected override void UpdateProperties(StringDictionary data)
		{
			base.UpdateProperties(data);
		}
	}

	private SPVirtualServer m_VirtualServer;

	private SPPropertyBag m_Properties;

	/// <summary>Gets the virtual server to which the configuration settings apply. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPVirtualServer" /> object that represents the virtual server.</returns>
	public SPVirtualServer VirtualServer => m_VirtualServer;

	/// <summary>Gets or sets a Boolean value that specifies whether Self-Service Site Creation is enabled on the virtual server. </summary>
	/// <returns>true if Self-Service Site Creation is enabled.</returns>
	public bool SelfServiceSiteCreationEnabled
	{
		get
		{
			string text = Properties["ssc"];
			if (text == null)
			{
				return false;
			}
			return string.Compare(text, "yes", ignoreCase: true, CultureInfo.InvariantCulture) == 0;
		}
		set
		{
			SPSite sPSite = VirtualServer.Sites["/"];
			bool flag = sPSite != null;
			if (value)
			{
				if (!flag)
				{
					throw new SPException(SPResource.GetString("NoRootSiteToEnableSsc"));
				}
				sPSite.ConfirmUsage(fDisableDeadSiteCheck: true);
			}
			else if (flag)
			{
				try
				{
					sPSite.ConfirmUsage(fDisableDeadSiteCheck: false);
				}
				catch (Exception)
				{
				}
			}
			Properties["ssc"] = (value ? "yes" : "no");
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether a secondary contact is required when using Self-Service Site Creation. </summary>
	/// <returns>true if a secondary contact is required; otherwise, false.</returns>
	public bool SelfServiceSiteCreationRequireContact
	{
		get
		{
			string text = Properties["ssc-contact"];
			if (text == null)
			{
				return false;
			}
			return string.Compare(text, "yes", ignoreCase: true, CultureInfo.InvariantCulture) == 0;
		}
		set
		{
			Properties["ssc-contact"] = (value ? "yes" : "no");
		}
	}

	/// <summary>Obsolete. The e-mail insert feature has been removed in Windows SharePoint Services 3.0. The EmailInsertsEnabled property always returns false, and setting the property has no effect. (In Windows SharePoint Services 2.0, the EmailInsertsEnabled property was used to get or set a Boolean value that specified whether document libraries on the virtual server can accept e-mail attachments, and is maintained for backward compatibility.)</summary>
	/// <returns>true if document libraries can accept e-mail attachments; otherwise, false.</returns>
	[Obsolete("E-Mail Inserts have been removed from WSS V3.")]
	public bool EmailInsertsEnabled
	{
		get
		{
			return false;
		}
		set
		{
		}
	}

	/// <summary>Obsolete. The e-mail insert feature has been removed in Windows SharePoint Services 3.0. The JobEmailInserts property always returns false, and setting the property has no effect. (In Windows SharePoint Services 2.0, the JobEmailInserts property was used to get or set a value that specified how often to check the public folder for new e-mail attachments for a document library, and is maintained for backward compatibility.)</summary>
	/// <returns>A string that specifies how often to check for new e-mail messages.</returns>
	[Obsolete("E-Mail Inserts have been removed from WSS V3.")]
	public string JobEmailInserts
	{
		get
		{
			return string.Empty;
		}
		set
		{
		}
	}

	/// <summary>Obsolete. The e-mail insert feature has been removed in Windows SharePoint Services 3.0. The PublicFolderUrl property always returns false, and setting the property has no effect. (In Windows SharePoint Services 2.0, the PublicFolderUrl property was used to get or set the server name and root path for the public folders to use for e-mail attachments in document libraries, and is maintained for backward compatibility.)</summary>
	/// <returns>A string that contains the server name and root path for the public folders.</returns>
	[Obsolete("The V2 E-Mail Inserts feature has been removed in V3.  This property always returns an empty string.  Setting this property has no effect.", true)]
	public string PublicFolderUrl
	{
		get
		{
			return string.Empty;
		}
		set
		{
		}
	}

	/// <summary>Gets or sets the outgoing URL that Windows SharePoint Services returns in response to a request that originates in the default zone. </summary>
	/// <returns>A string that contains the outgoing URL.</returns>
	public string DefaultZoneOutgoingUrl
	{
		get
		{
			return AlternateUrls.GetResponseUrl(SPUrlZone.Default).IncomingUrl;
		}
		set
		{
			if (string.IsNullOrEmpty(value) || !SPAlternateUrl.IsValidUrl(new Uri(value)))
			{
				throw new ArgumentException();
			}
			AlternateUrls.SetResponseUrl(new SPAlternateUrl(value, SPUrlZone.Default));
		}
	}

	/// <summary>Gets or sets the outgoing URL that Windows SharePoint Services returns in response to a request that originates in the intranet zone. </summary>
	/// <returns>A string that contains the outgoing URL.</returns>
	public string IntranetZoneOutgoingUrl
	{
		get
		{
			return AlternateUrls.GetResponseUrl(SPUrlZone.Intranet).IncomingUrl;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				AlternateUrls.UnsetResponseUrl(SPUrlZone.Intranet);
				return;
			}
			if (!SPAlternateUrl.IsValidUrl(new Uri(value)))
			{
				throw new ArgumentException();
			}
			AlternateUrls.SetResponseUrl(new SPAlternateUrl(value, SPUrlZone.Intranet));
		}
	}

	/// <summary>Gets or sets the outgoing URL that Windows SharePoint Services returns in response to a request that originates in the Internet zone. </summary>
	/// <returns>A string that contains the outgoing URL.</returns>
	public string InternetZoneOutgoingUrl
	{
		get
		{
			return AlternateUrls.GetResponseUrl(SPUrlZone.Internet).IncomingUrl;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				AlternateUrls.UnsetResponseUrl(SPUrlZone.Internet);
				return;
			}
			if (!SPAlternateUrl.IsValidUrl(new Uri(value)))
			{
				throw new ArgumentException();
			}
			AlternateUrls.SetResponseUrl(new SPAlternateUrl(value, SPUrlZone.Internet));
		}
	}

	/// <summary>Gets or sets the outgoing URL that Windows Windows SharePoint Services returns in response to a request that originates in the extranet zone. </summary>
	/// <returns>A string that contains the outgoing URL.</returns>
	public string ExtranetZoneOutgoingUrl
	{
		get
		{
			return AlternateUrls.GetResponseUrl(SPUrlZone.Extranet).IncomingUrl;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				AlternateUrls.UnsetResponseUrl(SPUrlZone.Extranet);
				return;
			}
			if (!SPAlternateUrl.IsValidUrl(new Uri(value)))
			{
				throw new ArgumentException();
			}
			AlternateUrls.SetResponseUrl(new SPAlternateUrl(value, SPUrlZone.Extranet));
		}
	}

	/// <summary>Gets or sets the outgoing URL that Windows SharePoint Services returns in response to a request originating in the custom zone. </summary>
	/// <returns>A string that contains the outgoing URL.</returns>
	public string CustomZoneOutgoingUrl
	{
		get
		{
			return AlternateUrls.GetResponseUrl(SPUrlZone.Custom).IncomingUrl;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				AlternateUrls.UnsetResponseUrl(SPUrlZone.Custom);
				return;
			}
			if (!SPAlternateUrl.IsValidUrl(new Uri(value)))
			{
				throw new ArgumentException();
			}
			AlternateUrls.SetResponseUrl(new SPAlternateUrl(value, SPUrlZone.Custom));
		}
	}

	/// <summary>Gets or sets a Boolean value that specifies whether event handlers for document libraries are enabled. </summary>
	/// <returns>true if event handlers are enabled; otherwise, false.</returns>
	[Obsolete("Use V3 style events")]
	public bool EventHandlersEnabled
	{
		get
		{
			string text = Properties["eventhandlersenabled"];
			if (text != null)
			{
				return string.Compare(text, bool.TrueString, ignoreCase: true, CultureInfo.InvariantCulture) == 0;
			}
			return false;
		}
		set
		{
			Properties["eventhandlersenabled"] = (value ? bool.TrueString : bool.FalseString);
		}
	}

	/// <summary>Gets the collection of alternate request URLs for the virtual server. </summary>
	/// <returns>An <see cref="Microsoft.SharePoint.Administration.SPAlternateUrlCollection" /> object that represents the URLs.</returns>
	public SPAlternateUrlCollection AlternateUrls => GetApplication().AlternateUrls;

	/// <summary>Gets the collection of prefixes for URLs that are used on the virtual server. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPPrefixCollection" /> object that represents the prefixes.</returns>
	public SPPrefixCollection Prefixes => GetApplication().Prefixes;

	/// <summary>Gets configuration settings that are used on the virtual server. </summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Utilities.SPPropertyBag" /> object that contains the virtual server configuration settings. For information about the string keys represented in the property bag, see "Command-Line Properties" in the Administrator's Guide for Windows SharePoint Services.</returns>
	public SPPropertyBag Properties
	{
		get
		{
			if (m_Properties == null)
			{
				m_Properties = new SPVirtualServerPropertyBagger(this).PropertyBag;
			}
			return m_Properties;
		}
	}

	internal SPVirtualServerConfig(SPVirtualServer virtualServer)
	{
		m_VirtualServer = virtualServer;
	}

	/// <summary>Returns the configuration settings for the virtual server as an XML string. </summary>
	/// <returns>A string that contains the configuration settings as an XML string.</returns>
	[Obsolete("This method is obsolete.  Please use properties directly.", true)]
	public string ToXmlString()
	{
		return null;
	}

	private SPWebApplication GetApplication()
	{
		return VirtualServer.WebApplication;
	}
}
