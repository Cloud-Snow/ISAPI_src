using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Search.Internal.Protocols.PeopleSoapProxy;
using Microsoft.SharePoint.Administration.Claims;

namespace Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006;

internal static class ClaimsFormatter
{
	private const string s_strPeopleWebServiceRelativeUrl = "/_vti_bin/people.asmx";

	private static Dictionary<Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.FormsProvider, bool> authProviders = new Dictionary<Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.FormsProvider, bool>();

	private static object lockObj = new object();

	public static string EncodeClaimFromFormsFullName(string farm, string fullName, Microsoft.Office.Server.Search.Internal.Protocols.CProtocolHelper protocolHelper)
	{
		bool isUser = IsUser(farm, fullName, protocolHelper);
		return EncodeClaimFromFormsFullName(fullName, isUser);
	}

	public static string EncodeClaimFromFormsFullName(string fullName, bool isUser)
	{
		SPClaim sPClaim = (isUser ? SPFormsClaimProvider.CreateMembershipClaim(fullName) : SPFormsClaimProvider.CreateRoleClaim(fullName));
		return sPClaim.ToEncodedString();
	}

	private static string GetProvider(string fullName)
	{
		if (string.IsNullOrEmpty(fullName))
		{
			throw new ArgumentNullException("PluggableACL full Name");
		}
		int num = fullName.IndexOf(':');
		if (num == -1)
		{
			throw new ArgumentException(null, "PluggableACL full Name : " + fullName);
		}
		return fullName.Substring(0, num);
	}

	private static bool IsUser(string farm, string fullName, Microsoft.Office.Server.Search.Internal.Protocols.CProtocolHelper protocolHelper)
	{
		Uri uri = new Uri(farm);
		string host = uri.Host;
		string provider = GetProvider(fullName);
		Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.FormsProvider key = new Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.FormsProvider(host, provider);
		bool value = true;
		lock (lockObj)
		{
			if (authProviders.TryGetValue(key, out value))
			{
				return value;
			}
		}
		Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.PeopleImpl peopleImpl = new Microsoft.Office.Server.Search.Internal.Protocols.SharePoint2006.PeopleImpl(protocolHelper);
		peopleImpl.Url = farm + "/_vti_bin/people.asmx";
		peopleImpl.Credentials = protocolHelper.GetCredentials(peopleImpl.Url);
		PrincipalInfo[] array = peopleImpl.ResolvePrincipals(new string[1] { fullName }, SPPrincipalType.User | SPPrincipalType.SecurityGroup, addToUserInfoList: false);
		if (array == null || array.Length == 0)
		{
			throw new Microsoft.Office.Server.Search.Internal.Protocols.CrawlException(fullName + "Cannot be resolved. Please verify your web.config file has the correct entries for role and membership provider.");
		}
		if (array.Length == 1 && array[0].IsResolved)
		{
			if (array[0].PrincipalType == SPPrincipalType.User)
			{
				value = true;
			}
			else
			{
				if (array[0].PrincipalType != SPPrincipalType.SecurityGroup)
				{
					throw new Microsoft.Office.Server.Search.Internal.Protocols.CrawlException(string.Concat(fullName, " Unrecognized PrincipalType ", array[0].PrincipalType, ". Please verify your web.config file has the correct entries for role and membership provider."));
				}
				value = false;
			}
			lock (lockObj)
			{
				bool value2 = false;
				if (authProviders.Count > 1000)
				{
					authProviders.Clear();
				}
				if (!authProviders.TryGetValue(key, out value2))
				{
					authProviders.Add(key, value);
				}
			}
			return value;
		}
		throw new Microsoft.Office.Server.Search.Internal.Protocols.CrawlException(fullName + " Cannot be resolved. Please verify your web.config file has the correct entries for role and membership provider.");
	}
}
