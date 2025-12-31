namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Specifies the format in which authentication credentials are provided to the crawl rule.</summary>
public enum CrawlRuleAuthenticationType
{
	/// <summary>Specifies that the default content access account credentials are provided to the crawl rule.</summary>
	DefaultRuleAccess,
	/// <summary>Specifies that NTLM authentication credentials are provided to the crawl rule.</summary>
	NTLMAccountRuleAccess,
	/// <summary>Specifies that Basic authentication credentials are provided to the crawl rule.</summary>
	BasicAccountRuleAccess,
	/// <summary>Specifies that Certificate authentication credentials are provided to the crawl rule.</summary>
	CertificateRuleAccess,
	/// <summary />
	FormRuleAccess,
	/// <summary />
	CookieRuleAccess,
	AnonymousAccess
}
