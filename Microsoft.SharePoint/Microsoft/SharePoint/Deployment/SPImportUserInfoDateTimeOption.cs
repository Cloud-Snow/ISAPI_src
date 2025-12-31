namespace Microsoft.SharePoint.Deployment;

/// <summary>Specifies the level of user information that is retained when content is imported. </summary>
public enum SPImportUserInfoDateTimeOption
{
	/// <summary>(Default) Specifies the retention of the author/editor with the Operator Account; also creates a current time/date stamp and replaces the user lookup with an empty string (""). </summary>
	None,
	/// <summary>Specifies the retention of Retain the original time/date stamp, but replaces the author/editor with the System Account and replaces the user lookup with an empty string ("").</summary>
	ReplaceUserWithSystemAccount,
	/// <summary>Specifies the retention of the original author/editor information, time/date stamp, and user lookup value.</summary>
	ImportAll
}
