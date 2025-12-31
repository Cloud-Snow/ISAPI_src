namespace Microsoft.Office.Server.Search.ContentProcessing.AclMapper;

public interface ISpoDsSearchResult
{
	string OnPremiseSecurityIdentifier { get; }

	string WindowsLiveNetId { get; }

	string ObjectSid { get; }
}
