using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Keywords;
using Microsoft.SharePoint.Search.Extended.Administration.WCF;

namespace Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

internal class ServiceClient<T, U> where T : ServiceLocator<U>
{
	protected const int CHUNK_SIZE = 100;

	protected T serviceLocator;

	internal ExceptionHandlingInterceptor interceptor;

	protected DomainObjectFactory domainObjectFactory;

	protected ClientDTOFactory dtoFactory;

	internal U Service => serviceLocator.Service;

	internal ServiceClient(T serviceLocator)
	{
		this.serviceLocator = serviceLocator;
		interceptor = new ServiceClientExceptionHandlingInterceptor(new ServiceClientExceptionHandler());
		domainObjectFactory = new WCFAwareRichDomainObjectFactory();
		dtoFactory = new SimpleClientDTOFactory();
	}
}
