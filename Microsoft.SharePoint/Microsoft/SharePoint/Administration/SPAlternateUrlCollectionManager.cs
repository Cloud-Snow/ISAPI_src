using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Xml;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides methods that can be used to perform operations on all the <see cref="T:Microsoft.SharePoint.Administration.SPAlternateUrlCollection" /> objects in the farm.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPAlternateUrlCollectionManager : SPPersistedChildCollection<SPAlternateUrlCollection>, IEnumerable<SPAlternateUrlCollection>, IEnumerable<SPAlternateUrl>, IEnumerable
{
	private const string SerializedUrlPrefix = "://";

	private static readonly int SerializedGuidLength = Guid.NewGuid().ToString("D").Length;

	private static readonly int SerializedUrlPathIndex = "://".Length + SerializedGuidLength;

	private SPVolatileCache<Uri, SPAlternateUrl> m_Cache;

	private static int s_UnmappedURLAccesses = 25;

	internal string Xml
	{
		get
		{
			StringBuilder stringBuilder = new StringBuilder();
			using (StringWriter w = new StringWriter(stringBuilder, CultureInfo.InvariantCulture))
			{
				XmlTextWriter xmlTextWriter = new XmlTextWriter(w);
				xmlTextWriter.Formatting = Formatting.Indented;
				xmlTextWriter.WriteStartElement("AlternateDomains");
				xmlTextWriter.WriteRaw("\r\n");
				using (IEnumerator<SPAlternateUrlCollection> enumerator = GetEnumerator())
				{
					while (enumerator.MoveNext())
					{
						SPAlternateUrlCollection current = enumerator.Current;
						xmlTextWriter.WriteRaw(current.GetXmlInternal(includeRootElement: false));
						xmlTextWriter.WriteRaw("\r\n");
					}
				}
				xmlTextWriter.WriteEndElement();
				xmlTextWriter.Close();
			}
			return stringBuilder.ToString();
		}
	}

	internal SPAlternateUrlCollectionManager(SPFarm farm)
		: base((SPPersistedObject)farm)
	{
	}

	/// <summary>Replaces the scheme, host, and port of the specified URI with a mapped alternate access URI.</summary>
	/// <returns>A System.Uri object that represents the mapped alternate access URI.</returns>
	/// <param name="requestUri">A System.Uri object that specifies the request URI to rebuild using the correct response URI base.</param>
	public Uri RebaseUriWithAlternateUri(Uri requestUri)
	{
		return RebaseUriWithAlternateUri(requestUri, null);
	}

	/// <summary>Replaces the scheme, host, and port of the specified URI with the alternate access URI for the specified zone.</summary>
	/// <returns>A System.Uri object that represents the mapped alternate access URI.</returns>
	/// <param name="requestUri">A System.Uri object that specifies the request URI to rebuild using the correct response URI base.   </param>
	/// <param name="desiredZone">A <see cref="T:Microsoft.SharePoint.Administration.SPUrlZone" /> value that specifies the zone of the response URI.  </param>
	public Uri RebaseUriWithAlternateUri(Uri requestUri, SPUrlZone? desiredZone)
	{
		if (requestUri.IsFile)
		{
			return requestUri;
		}
		Uri uri = SPAlternateUrl.Canonicalize(requestUri);
		SPAlternateUrl sPAlternateUrl = LookupAlternateUrl(uri);
		if (sPAlternateUrl == null)
		{
			if (requestUri.IsLoopback)
			{
				UriBuilder uriBuilder = new UriBuilder(uri);
				uriBuilder.Host = Environment.MachineName;
				sPAlternateUrl = LookupAlternateUrl(uriBuilder.Uri);
			}
			if (sPAlternateUrl == null)
			{
				SPFarm sPFarm = base.Parent as SPFarm;
				if (sPFarm != null && desiredZone.HasValue)
				{
					ISPSiteLookupInfo iSPSiteLookupInfo = SPSiteCache.LookupHostHeaderSite(requestUri, sPFarm);
					if (iSPSiteLookupInfo != null)
					{
						_ = iSPSiteLookupInfo.SiteId;
						if (iSPSiteLookupInfo.SiteId != Guid.Empty)
						{
							Uri uri2 = null;
							if (desiredZone.Value != SPUrlZone.Default)
							{
								SPSite.VerifyMultiUrlMode();
								uri2 = SPAlternateUrl.GetHostNamedSiteUrl(iSPSiteLookupInfo.SiteId, desiredZone.Value, sPFarm);
							}
							if (uri2 == null)
							{
								uri2 = new Uri(SPHostHeaderSiteUri.GetSchemeString(iSPSiteLookupInfo.HostHeaderSiteUriScheme) + Uri.SchemeDelimiter + iSPSiteLookupInfo.Path);
							}
							UriBuilder uriBuilder2 = new UriBuilder(requestUri);
							uriBuilder2.Host = uri2.Host;
							uriBuilder2.Port = uri2.Port;
							uriBuilder2.Scheme = uri2.Scheme;
							return uriBuilder2.Uri;
						}
					}
				}
				return requestUri;
			}
		}
		return RebaseUriWithAlternateUriCore(requestUri, sPAlternateUrl, desiredZone);
	}

	internal static SPAlternateUrl HandleUnmappedRequestUrl(Uri requestUri, SPAlternateUrlCollection collection)
	{
		bool flag = SPAdministrationServiceUtilities.IsCurrentUserMachineAdmin();
		if (Interlocked.Decrement(ref s_UnmappedURLAccesses) > 0 || flag)
		{
			string leftPart = requestUri.GetLeftPart(UriPartial.Authority);
			ULSEvent.eventAAMNotConfigured.Send(collection.GetResponseUrl(SPUrlZone.Default).IncomingUrl, leftPart, leftPart);
		}
		SPAlternateUrl sPAlternateUrl = new SPAlternateUrl(SPAlternateUrl.Canonicalize(requestUri), SPUrlZone.Default);
		sPAlternateUrl.SetCollection(collection);
		sPAlternateUrl.SetAsContextUri();
		return sPAlternateUrl;
	}

	internal Uri RebaseUriWithAlternateUriCore(Uri requestUri, SPAlternateUrl alternateRequestUri, SPUrlZone? desiredZone)
	{
		if (requestUri.IsFile)
		{
			return requestUri;
		}
		if (alternateRequestUri == null)
		{
			return requestUri;
		}
		Uri uri = alternateRequestUri.Collection.GetResponseUrl(desiredZone.HasValue ? desiredZone.Value : alternateRequestUri.UrlZone).Uri;
		UriBuilder uriBuilder = new UriBuilder(requestUri);
		uriBuilder.Scheme = uri.Scheme;
		uriBuilder.Host = uri.Host;
		uriBuilder.Port = uri.Port;
		return uriBuilder.Uri;
	}

	/// <summary>Returns the <see cref="T:Microsoft.SharePoint.Administration.SPAlternateUrl" /> object that contains the specified URL.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.Administration.SPAlternateUrl" /> object.</returns>
	/// <param name="canonicalRequestUri">A System.Uri object that specifies the URL of the <see cref="T:Microsoft.SharePoint.Administration.SPAlternateUrl" /> object.</param>
	public SPAlternateUrl LookupAlternateUrl(Uri canonicalRequestUri)
	{
		SPVolatileCache<Uri, SPAlternateUrl> sPVolatileCache = m_Cache;
		if (sPVolatileCache == null)
		{
			sPVolatileCache = new SPVolatileCache<Uri, SPAlternateUrl>("Alternate Url Lookup Cache");
			using (IEnumerator<SPAlternateUrlCollection> enumerator = GetEnumerator())
			{
				while (enumerator.MoveNext())
				{
					SPAlternateUrlCollection current = enumerator.Current;
					foreach (SPAlternateUrl item in current)
					{
						sPVolatileCache[item.Uri] = item;
					}
				}
			}
			m_Cache = sPVolatileCache;
		}
		return sPVolatileCache[canonicalRequestUri];
	}

	/// <summary>Serializes the specified URL in a format appropriate for persistent storage.</summary>
	/// <returns>A string that contains the serialized URL.</returns>
	/// <param name="url">A string containing the URL to serialize.   </param>
	public string SerializeUrlForStorage(string url)
	{
		if (string.IsNullOrEmpty(url))
		{
			return url;
		}
		int num = url.IndexOf(Uri.SchemeDelimiter);
		if (-1 == num)
		{
			return url;
		}
		num += Uri.SchemeDelimiter.Length;
		int num2 = url.IndexOf('/', num);
		Uri canonicalRequestUri;
		if (-1 == num2)
		{
			num2 = url.Length;
			canonicalRequestUri = new Uri(url);
		}
		else
		{
			canonicalRequestUri = new Uri(url.Substring(0, num2 + 1));
		}
		SPAlternateUrl sPAlternateUrl = LookupAlternateUrl(canonicalRequestUri);
		if (sPAlternateUrl == null)
		{
			return url;
		}
		SPAlternateUrlCollection collection = sPAlternateUrl.Collection;
		if (null == collection)
		{
			return url;
		}
		SPAlternateUrl responseUrl = collection.GetResponseUrl(SPUrlZone.Default);
		if (responseUrl == null)
		{
			return url;
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(responseUrl.IncomingUrl);
		stringBuilder.Append(url, num2, url.Length - num2);
		return stringBuilder.ToString();
	}

	/// <summary>Deserializes the specified string into the appropriate URL for the specified URL zone.</summary>
	/// <returns>A string containing the deserialized URL.</returns>
	/// <param name="serializedUrl">The string from which to deserialize the URL.  </param>
	/// <param name="zone">A <see cref="T:Microsoft.SharePoint.Administration.SPUrlZone" /> value that specifies the zone.     </param>
	public string DeserializeUrlFromStorage(string serializedUrl, SPUrlZone zone)
	{
		return DeserializeUrlFromStorage(serializedUrl, zone, bOriginalString: true);
	}

	internal string DeserializeUrlFromStorage(string serializedUrl, SPUrlZone zone, bool bOriginalString)
	{
		if (!SPAlternateUrl.IsValidUrlZone(zone))
		{
			throw new ArgumentOutOfRangeException("zone");
		}
		if (string.IsNullOrEmpty(serializedUrl))
		{
			return serializedUrl;
		}
		if ('/' == serializedUrl[0] || -1 == serializedUrl.IndexOf(Uri.SchemeDelimiter))
		{
			return serializedUrl;
		}
		Uri uri = RebaseUriWithAlternateUri(new Uri(serializedUrl), zone);
		if (null == uri)
		{
			return serializedUrl;
		}
		if (!bOriginalString)
		{
			return uri.AbsoluteUri;
		}
		return uri.OriginalString;
	}

	internal void FlushCaches()
	{
		m_Cache = null;
		SPWebApplication.FlushCaches();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator<SPAlternateUrl> IEnumerable<SPAlternateUrl>.GetEnumerator()
	{
		using IEnumerator<SPAlternateUrlCollection> enumerator = GetEnumerator();
		while (enumerator.MoveNext())
		{
			SPAlternateUrlCollection collection = enumerator.Current;
			foreach (SPAlternateUrl item in collection)
			{
				yield return item;
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator IEnumerable.GetEnumerator()
	{
		using IEnumerator<SPAlternateUrlCollection> enumerator = GetEnumerator();
		while (enumerator.MoveNext())
		{
			SPAlternateUrlCollection collection = enumerator.Current;
			foreach (SPAlternateUrl item in collection)
			{
				yield return item;
			}
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	IEnumerator<SPAlternateUrlCollection> IEnumerable<SPAlternateUrlCollection>.GetEnumerator()
	{
		using IEnumerator<SPAlternateUrlCollection> enumerator = GetEnumerator();
		while (enumerator.MoveNext())
		{
			yield return enumerator.Current;
		}
	}
}
