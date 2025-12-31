using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Text;
using Microsoft.Ceres.ContentEngine.ContentPush.AzureBroker;
using Microsoft.Ceres.ContentEngine.Processing.Security;
using Microsoft.Ceres.CoreServices.Services.Node;
using Microsoft.Ceres.Diagnostics;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Directory;
using Microsoft.Office.Server.Search.Administration.Utilities;
using Microsoft.Office.Server.Search.ContentProcessing.Util;

namespace Microsoft.Office.Server.Search.ContentProcessing.AclMapper;

public class AclMapper
{
	internal const string DefaultOnPremiseSecurityIdentifierPropertyName = "msOnline-OnPremiseSecurityIdentifier";

	internal const string DefaultWindowsLiveNetIdPropertyName = "spo-windowslivenetid";

	internal const string DefaultObjectSidPropertyName = "objectSid";

	internal const string DefaultSidEncoderType = "byteArray";

	internal const int DefaultCacheSize = 10000;

	internal const int DefaultMaxSidsPerQuery = 50;

	internal const string StringSidEncoderType = "string";

	internal const string SsaPropertyCacheSize = "AclMapper_CacheSize";

	internal const string SsaPropertySourceAttribute = "AclMapper_SourceAttribute";

	internal const string SsaPropertyPuidAttribute = "AclMapper_PUIDAttribute";

	internal const string SsaPropertyGroupSidAttribute = "AclMapper_GroupSIDAttribute";

	internal const string SsaPropertyUseLdapS = "AclMapper_UseLdapS";

	internal const string SsaPropertyMaxSidsPerQuery = "AclMapper_MaxSidsPerQuery";

	internal const string SsaPropertyAllowUnmappedSids = "AclMapper_AllowUnmappedSids";

	internal const string SsaPropertyMappedUserClaimType = "AclMapper_MappedUserClaimType";

	internal const string SsaPropertyMappedGroupClaimType = "AclMapper_MappedGroupClaimType";

	internal const string SsaPropertyMappedUserClaimIssuer = "AclMapper_MappedUserClaimIssuer";

	internal const string SsaPropertyMappedGroupClaimIssuer = "AclMapper_MappedGroupClaimIssuer";

	internal const string SsaPropertySidEncoderType = "AclMapper_SidEncoderType";

	private static readonly string DefaultMappedUserClaimType = SecurityConstants.DefaultClaimTypes['h'];

	private static readonly string DefaultMappedGroupClaimType = SecurityConstants.DefaultClaimTypes['-'];

	private static readonly string StringClaimValueType = SecurityConstants.KnownClaimValueTypes['.'];

	private static readonly string DefaultMappedGroupClaimIssuer = "forms:rolemanager";

	private static readonly string DefaultMappedUserClaimIssuer = "forms:membership";

	private static readonly string SharePointIsAuthenticatedClaimType = SecurityConstants.DefaultClaimTypes['('];

	private static readonly string IdentityProviderClaimType = SecurityConstants.DefaultClaimTypes['!'];

	private static readonly string IdentityProviderWindowsClaimValue = "windows";

	private static readonly string SecurityTokenServiceIssuer = SecurityConstants.KnownClaimIssuers['s'];

	private static readonly HashSet<string> SidsToKeep = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

	private static HashSet<string> EveryoneSids = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "S-1-1-0", "S-1-5-11" };

	private static HashSet<string> SidsToDrop = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
	{
		"S-1-0", "S-1-0-0", "S-1-1", "S-1-2", "S-1-2-0", "S-1-2-1", "S-1-3", "S-1-3-0", "S-1-3-1", "S-1-3-2",
		"S-1-3-3", "S-1-3-4", "S-1-5-80-0", "S-1-4", "S-1-5", "S-1-5-1", "S-1-5-2", "S-1-5-3", "S-1-5-4", "S-1-5-6",
		"S-1-5-7", "S-1-5-8", "S-1-5-9", "S-1-5-10", "S-1-5-12", "S-1-5-13", "S-1-5-14", "S-1-5-15", "S-1-5-17", "S-1-5-18",
		"S-1-5-19", "S-1-5-20", "S-1-5-32-544", "S-1-5-32-545", "S-1-5-32-546", "S-1-5-32-547", "S-1-5-32-548", "S-1-5-32-549", "S-1-5-32-550", "S-1-5-32-551",
		"S-1-5-32-552", "S-1-5-64-10", "S-1-5-64-14", "S-1-5-64-21", "S-1-5-80", "S-1-5-80-0", "S-1-5-83-0", "S-1-16-0", "S-1-16-4096", "S-1-16-8192",
		"S-1-16-8448", "S-1-16-12288", "S-1-16-16384", "S-1-16-20480", "S-1-16-28672", "S-1-5-32-554", "S-1-5-32-555", "S-1-5-32-556", "S-1-5-32-557", "S-1-5-32-558",
		"S-1-5-32-559", "S-1-5-32-560", "S-1-5-32-561", "S-1-5-32-562", "S-1-5-32-569", "S-1-5-32-573", "S-1-5-32-574", "S-1-5-32-575", "S-1-5-32-576", "S-1-5-32-577",
		"S-1-5-32-578", "S-1-5-32-579", "S-1-5-32-580"
	};

	private readonly Microsoft.Office.Server.Search.ContentProcessing.AclMapper.Cache<string, Claim> claimsCache;

	private readonly ISpoDsSearcher searcher;

	private readonly ITenantIdMapper tenantIdMapper;

	private readonly ISidEncoder sidEncoder;

	private bool useLdapS;

	private bool allowUnmappedSids;

	private int maxSidsPerQuery;

	internal int SidLookups;

	internal int SidCacheHits;

	internal int SidMappingFailures;

	internal int LdapLookups;

	internal long LdapLookupTime;

	internal readonly string mappedUserClaimType = DefaultMappedUserClaimType;

	internal readonly string mappedGroupClaimType = DefaultMappedGroupClaimType;

	internal readonly string mappedUserClaimIssuer = DefaultMappedUserClaimIssuer;

	internal readonly string mappedGroupClaimIssuer = DefaultMappedGroupClaimIssuer;

	public static AclMapper Create(INodeLocal nodeLocal)
	{
		int num = 10000;
		string text = "msOnline-OnPremiseSecurityIdentifier";
		string text2 = "spo-windowslivenetid";
		string text3 = "objectSid";
		string text4 = "byteArray";
		bool fallback = false;
		bool fallback2 = true;
		int fallback3 = 50;
		string fallback4 = DefaultMappedUserClaimType;
		string fallback5 = DefaultMappedGroupClaimType;
		string fallback6 = DefaultMappedUserClaimIssuer;
		string fallback7 = DefaultMappedGroupClaimIssuer;
		if (nodeLocal != null)
		{
			num = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetIntProperty(nodeLocal, "AclMapper_CacheSize", num);
			text = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(nodeLocal, "AclMapper_SourceAttribute", text);
			text2 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(nodeLocal, "AclMapper_PUIDAttribute", text2);
			text3 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(nodeLocal, "AclMapper_GroupSIDAttribute", text3);
			text4 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(nodeLocal, "AclMapper_SidEncoderType", text4);
			fallback = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetBoolProperty(nodeLocal, "AclMapper_UseLdapS", fallback);
			fallback2 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetBoolProperty(nodeLocal, "AclMapper_AllowUnmappedSids", fallback2);
			fallback4 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(nodeLocal, "AclMapper_MappedUserClaimType", fallback4);
			fallback5 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(nodeLocal, "AclMapper_MappedGroupClaimType", fallback5);
			fallback6 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(nodeLocal, "AclMapper_MappedUserClaimIssuer", fallback6);
			fallback7 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetStringProperty(nodeLocal, "AclMapper_MappedGroupClaimIssuer", fallback7);
			fallback3 = Microsoft.Office.Server.Search.ContentProcessing.Util.SsaUtil.GetIntProperty(nodeLocal, "AclMapper_MaxSidsPerQuery", fallback3);
		}
		SpoDsSearcher spoDsSearcher = new SpoDsSearcher();
		spoDsSearcher.SetWindowsLiveNetIdPropertyName(text2);
		spoDsSearcher.SetObjectSidPropertyName(text3);
		spoDsSearcher.SetOnPremiseSecurityIdentifierPropertyName(text);
		Microsoft.Office.Server.Search.ContentProcessing.AclMapper.SpoTenantIdMapper spoTenantIdMapper = new Microsoft.Office.Server.Search.ContentProcessing.AclMapper.SpoTenantIdMapper(nodeLocal);
		ISidEncoder sidEncoder = ((string.Compare(text4, "string", StringComparison.OrdinalIgnoreCase) != 0) ? ((ISidEncoder)new ByteArraySidEncoder()) : ((ISidEncoder)new StringSidEncoder()));
		return new AclMapper(spoDsSearcher, spoTenantIdMapper, sidEncoder, num, fallback, fallback2, fallback3, fallback4, fallback5, fallback6, fallback7);
	}

	public AclMapper(ISpoDsSearcher searcher, ITenantIdMapper tenantIdMapper, ISidEncoder sidEncoder, int cacheSize, bool useLdapS, bool allowUnmappedSids, int maxSidsPerQuery, string mappedUserClaimType, string mappedGroupClaimType, string mappedUserClaimIssuer, string mappedGroupClaimIssuer)
	{
		this.searcher = searcher;
		this.tenantIdMapper = tenantIdMapper;
		this.sidEncoder = sidEncoder;
		this.useLdapS = useLdapS;
		this.allowUnmappedSids = allowUnmappedSids;
		this.maxSidsPerQuery = maxSidsPerQuery;
		this.mappedUserClaimType = mappedUserClaimType ?? DefaultMappedUserClaimType;
		this.mappedGroupClaimType = mappedGroupClaimType ?? DefaultMappedGroupClaimType;
		this.mappedUserClaimIssuer = mappedUserClaimIssuer ?? DefaultMappedUserClaimIssuer;
		this.mappedGroupClaimIssuer = mappedGroupClaimIssuer ?? DefaultMappedGroupClaimIssuer;
		claimsCache = new Microsoft.Office.Server.Search.ContentProcessing.AclMapper.Cache<string, Claim>(cacheSize);
	}

	public AclMapper(ISpoDsSearcher searcher, ITenantIdMapper tenantIdMapper, ISidEncoder sidEncoder, bool allowUnmappedSids)
		: this(searcher, tenantIdMapper, sidEncoder, 10000, useLdapS: false, allowUnmappedSids, 50, DefaultMappedUserClaimType, DefaultMappedGroupClaimType, DefaultMappedUserClaimIssuer, DefaultMappedGroupClaimIssuer)
	{
	}

	public AclMapper(ISpoDsSearcher searcher, ITenantIdMapper tenantIdMapper, ISidEncoder sidEncoder, bool allowUnmappedSids, int maxSidsPerQuery)
		: this(searcher, tenantIdMapper, sidEncoder, 10000, useLdapS: false, allowUnmappedSids, maxSidsPerQuery, DefaultMappedUserClaimType, DefaultMappedGroupClaimType, DefaultMappedUserClaimIssuer, DefaultMappedGroupClaimIssuer)
	{
	}

	public Claim CreateEveryoneExceptExternalUsersClaim(Guid tenantId)
	{
		return new Claim(DefaultMappedGroupClaimType, string.Format(CultureInfo.InvariantCulture, "spo-grid-all-users/{0}", new object[1] { tenantId }), StringClaimValueType, "SharePoint", DefaultMappedGroupClaimIssuer);
	}

	public ClaimsCollection Map(Guid tenantId, ClaimsCollection claims)
	{
		ClaimsCollection claimsCollection = new ClaimsCollection();
		Dictionary<string, ClaimsCollectionEntry> dictionary = new Dictionary<string, ClaimsCollectionEntry>();
		foreach (ClaimsCollectionEntry claim in claims)
		{
			if (SharePointIsAuthenticatedClaimType.Equals(claim.Claim.ClaimType, StringComparison.OrdinalIgnoreCase) && StringClaimValueType.Equals(claim.Claim.ValueType, StringComparison.OrdinalIgnoreCase) && "true".Equals(claim.Claim.Value, StringComparison.OrdinalIgnoreCase) && "SharePoint".Equals(claim.Claim.Issuer, StringComparison.OrdinalIgnoreCase) && SecurityTokenServiceIssuer.Equals(claim.Claim.OriginalIssuer, StringComparison.OrdinalIgnoreCase))
			{
				claimsCollection.AddEntryAndNormalize(new ClaimsCollectionEntry(CreateEveryoneExceptExternalUsersClaim(tenantId), claim.IsDeny));
				continue;
			}
			if (IdentityProviderClaimType.Equals(claim.Claim.ClaimType, StringComparison.OrdinalIgnoreCase))
			{
				if (StringClaimValueType.Equals(claim.Claim.ValueType, StringComparison.OrdinalIgnoreCase) && IdentityProviderWindowsClaimValue.Equals(claim.Claim.Value, StringComparison.OrdinalIgnoreCase) && "SharePoint".Equals(claim.Claim.Issuer, StringComparison.OrdinalIgnoreCase) && SecurityTokenServiceIssuer.Equals(claim.Claim.OriginalIssuer, StringComparison.OrdinalIgnoreCase))
				{
					claimsCollection.AddEntryAndNormalize(new ClaimsCollectionEntry(CreateEveryoneExceptExternalUsersClaim(tenantId), claim.IsDeny));
				}
				continue;
			}
			if (!SecurityConstants.IsSidClaim(claim.Claim.ClaimType))
			{
				claimsCollection.AddEntryAndNormalize(claim);
				continue;
			}
			string value = claim.Claim.Value;
			if (value == null)
			{
				continue;
			}
			value = value.ToUpper();
			if (EveryoneSids.Contains(value))
			{
				claimsCollection.AddEntryAndNormalize(new ClaimsCollectionEntry(CreateEveryoneExceptExternalUsersClaim(tenantId), claim.IsDeny));
			}
			else if (SidsToKeep.Contains(value))
			{
				claimsCollection.AddEntryAndNormalize(claim);
			}
			else
			{
				if (SidsToDrop.Contains(value))
				{
					continue;
				}
				SidLookups++;
				Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<string, Claim> cacheEntry = claimsCache.Get(value, 0L);
				ClaimsCollectionEntry value2;
				if (cacheEntry != null)
				{
					SidCacheHits++;
					claim.Claim = cacheEntry.Value;
					claimsCollection.AddEntryAndNormalize(claim);
				}
				else if (dictionary.TryGetValue(value, out value2))
				{
					if (value2.IsDeny != claim.IsDeny)
					{
						value2.IsDeny = true;
					}
				}
				else
				{
					dictionary.Add(value, claim);
				}
			}
		}
		if (dictionary.Count > 0)
		{
			Stopwatch stopwatch = new Stopwatch();
			bool flag = false;
			int count = dictionary.Count;
			int num = 0;
			stopwatch.Start();
			LdapLookups++;
			try
			{
				string text = tenantIdMapper.Convert(tenantId);
				if (Guid.Empty.Equals(tenantId) && string.IsNullOrEmpty(text))
				{
					foreach (KeyValuePair<string, ClaimsCollectionEntry> item in dictionary)
					{
						claimsCollection.AddEntry(item.Value);
					}
					num = count;
				}
				else
				{
					if (string.IsNullOrEmpty(text))
					{
						throw new DirectoryObjectNotFoundException($"No SPODS directory context available for ACL mapping for tenant {tenantId}. (Tenant not on-boarded for hybrid push?)");
					}
					if (text.IndexOf('/') < 0)
					{
						StringBuilder stringBuilder = new StringBuilder();
						int num2 = 0;
						int num3;
						while ((num3 = text.IndexOf(",dc=", num2, StringComparison.OrdinalIgnoreCase)) >= num2)
						{
							num3 += ",dc=".Length;
							num2 = text.IndexOf(',', num3);
							if (num2 < 0)
							{
								num2 = text.Length;
							}
							if (stringBuilder.Length > 0)
							{
								stringBuilder.Append('.');
							}
							stringBuilder.Append(text.Substring(num3, num2 - num3));
						}
						if (stringBuilder.Length > 0)
						{
							stringBuilder.Append('/').Append(text);
							text = stringBuilder.ToString();
						}
					}
					string ldapQuery = (useLdapS ? "LDAPS://" : "LDAP://") + text;
					ClaimsCollection claimsCollection2 = AdLookup(ldapQuery, dictionary);
					claimsCollection.UnionWith(claimsCollection2);
					num = claimsCollection2.Count;
				}
				flag = true;
			}
			finally
			{
				stopwatch.Stop();
				long elapsedMilliseconds = stopwatch.ElapsedMilliseconds;
				LdapLookupTime += elapsedMilliseconds;
				ULS.SendTraceTag(6853389u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "ACL Mapper:  Directory lookup for tenant <name>{0}</name>:  {1} claims, {2} results in {3} ms ({4})", tenantId, count, num, elapsedMilliseconds, flag ? "success" : "exception");
				ULS.SendTraceTag(6853390u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "ACL Mapper:  SID Lookups: {0}, Cache hits: {1}, Failing: {2};   LDAP lookups: {3}, avg: {4} ms", SidLookups, SidCacheHits, SidMappingFailures, LdapLookups, LdapLookupTime / LdapLookups);
			}
		}
		return claimsCollection;
	}

	private ClaimsCollection AdLookup(string ldapQuery, Dictionary<string, ClaimsCollectionEntry> claimsToLookup)
	{
		ClaimsCollection claimsCollection = new ClaimsCollection();
		List<string> list = new List<string>(1);
		StringBuilder stringBuilder = null;
		int num = maxSidsPerQuery;
		foreach (ClaimsCollectionEntry value in claimsToLookup.Values)
		{
			if (num >= maxSidsPerQuery)
			{
				if (stringBuilder == null)
				{
					stringBuilder = new StringBuilder();
				}
				else
				{
					list.Add(BuildFilterEnd(stringBuilder));
				}
				BuildFilterStart(stringBuilder);
				num = 0;
			}
			BuildFilterAppend(stringBuilder, value);
			num++;
		}
		if (stringBuilder != null)
		{
			list.Add(BuildFilterEnd(stringBuilder));
		}
		foreach (string item in list)
		{
			AdLookupBatch(ldapQuery, item, claimsCollection, claimsToLookup);
		}
		if (claimsToLookup.Count != 0)
		{
			if (!allowUnmappedSids)
			{
				throw new MissingSpodsResponseException("Not all SIDs have been mapped. Failing document.");
			}
			foreach (KeyValuePair<string, ClaimsCollectionEntry> item2 in claimsToLookup)
			{
				claimsCollection.AddClaim(item2.Value.Claim, item2.Value.IsDeny);
				claimsCache.Update(item2.Key, item2.Value.Claim, 0L);
			}
		}
		return claimsCollection;
	}

	private void AdLookupBatch(string ldapQuery, string queryFilter, ClaimsCollection mappedClaims, IDictionary<string, ClaimsCollectionEntry> claimsToLookup)
	{
		List<string> list = new List<string>();
		searcher.SetQuery(ldapQuery);
		searcher.SetFilter(queryFilter);
		IEnumerable<ISpoDsSearchResult> enumerable = searcher.Execute();
		foreach (ISpoDsSearchResult item in enumerable)
		{
			string onPremiseSecurityIdentifier = item.OnPremiseSecurityIdentifier;
			if (onPremiseSecurityIdentifier == null)
			{
				ULS.SendTraceTag(6853391u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.High, "OnPremiseSecurityIdentifier not found in the SPODS result");
				continue;
			}
			if (!claimsToLookup.TryGetValue(onPremiseSecurityIdentifier, out var value))
			{
				ULS.SendTraceTag(6853392u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.High, "SPODS result contained a unknown SID");
				continue;
			}
			Claim claim = null;
			string windowsLiveNetId = item.WindowsLiveNetId;
			if (windowsLiveNetId != null)
			{
				claim = new Claim(mappedUserClaimType, windowsLiveNetId, StringClaimValueType, "SharePoint", mappedUserClaimIssuer);
			}
			else
			{
				string objectSid = item.ObjectSid;
				if (objectSid == null)
				{
					list.Add(onPremiseSecurityIdentifier);
					continue;
				}
				claim = new Claim(mappedGroupClaimType, objectSid, StringClaimValueType, "SharePoint", mappedGroupClaimIssuer);
			}
			if (claim != null)
			{
				mappedClaims.AddClaim(claim, value.IsDeny);
				claimsToLookup.Remove(onPremiseSecurityIdentifier);
				claimsCache.Update(onPremiseSecurityIdentifier, claim, 0L);
			}
		}
		if (ULS.ShouldTrace(ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose))
		{
			if (list.Count != 0)
			{
				ULS.SendTraceTag(6903699u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose, "Received an ActiveDirectory response which does not contain either WindowsLive id or an object sid. SIDs: {0}", string.Join(", ", list));
			}
			if (claimsToLookup.Count != 0)
			{
				ULS.SendTraceTag(6903700u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Verbose, "Found unmapped SIDs: {0}", string.Join(", ", claimsToLookup.Keys));
			}
		}
		SidMappingFailures += claimsToLookup.Count;
		if (list.Count != 0)
		{
			throw new InvalidSpodsResponseException("Received a ActiveDirectory response(s) without WindowsLive id or a object sid. Failing document.");
		}
	}

	private void BuildFilterStart(StringBuilder filterBuilder)
	{
		filterBuilder.Clear();
		filterBuilder.Append("(|");
	}

	private void BuildFilterAppend(StringBuilder filterBuilder, ClaimsCollectionEntry entry)
	{
		string value;
		try
		{
			value = sidEncoder.EncodeSid(entry.Claim.Value);
		}
		catch (ArgumentException)
		{
			return;
		}
		filterBuilder.Append("(");
		filterBuilder.Append(searcher.GetOnPremiseSecurityIdentifierPropertyName());
		filterBuilder.Append("=");
		filterBuilder.Append(value);
		filterBuilder.Append(")");
	}

	private string BuildFilterEnd(StringBuilder filterBuilder)
	{
		filterBuilder.Append(")");
		return filterBuilder.ToString();
	}
}
