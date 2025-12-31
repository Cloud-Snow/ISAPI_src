using System.Net;
using Microsoft.Ceres.ContentEngine.ContentPush.AzureBroker;
using Microsoft.Ceres.Diagnostics;
using Microsoft.Office.Server.Search.ContentPush;

namespace Microsoft.Office.Server.Search.ContentProcessing.StorageComponent;

internal class AzureCredentialsService : IAzureCredentialsService
{
	public ICredentials GetCredentials(string serviceTenant)
	{
		ULS.SendTraceTag(6919301u, ULSCat.msoulscat_SEARCH_ContentProcessing, ULSTraceLevel.Medium, "Service tenant: {0}", serviceTenant);
		if (string.IsNullOrEmpty(serviceTenant))
		{
			return null;
		}
		return SearchContentServiceClientHelper.GetCredentials(null, serviceTenant);
	}
}
