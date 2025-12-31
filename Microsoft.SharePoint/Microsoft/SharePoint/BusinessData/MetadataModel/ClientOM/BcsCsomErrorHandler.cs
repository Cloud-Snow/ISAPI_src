using System;
using System.Net;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.ClientOM;

[ClientServiceProcessingHandler]
internal sealed class BcsCsomErrorHandler : ClientServiceProcessingHandler
{
	protected internal override bool TryGetErrorInformation(Exception ex, out ErrorInformation errorInformation)
	{
		errorInformation = null;
		if (ex is HybridSsoAuthenticationException ex2)
		{
			errorInformation = new ErrorInformation();
			errorInformation.ErrorValue = ex2.CredentialEntryUrl.OriginalString;
			errorInformation.Message = ex2.Message;
			errorInformation.HttpStatusCode = HttpStatusCode.Unauthorized;
			return true;
		}
		return false;
	}
}
