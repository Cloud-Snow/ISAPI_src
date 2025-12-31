using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal sealed class SearchApplicationIsExtendedConnectorException : SearchQueryException
{
	internal SearchApplicationIsExtendedConnectorException()
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchApplicationIsExtendedConnector))
	{
	}

	internal SearchApplicationIsExtendedConnectorException(Exception innerEx)
		: base(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchApplicationIsExtendedConnector), innerEx)
	{
	}

	private SearchApplicationIsExtendedConnectorException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
