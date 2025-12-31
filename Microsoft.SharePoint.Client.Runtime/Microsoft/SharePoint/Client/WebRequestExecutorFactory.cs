namespace Microsoft.SharePoint.Client;

public abstract class WebRequestExecutorFactory
{
	public abstract WebRequestExecutor CreateWebRequestExecutor(ClientRuntimeContext context, string requestUrl);

	protected WebRequestExecutorFactory()
	{
	}
}
