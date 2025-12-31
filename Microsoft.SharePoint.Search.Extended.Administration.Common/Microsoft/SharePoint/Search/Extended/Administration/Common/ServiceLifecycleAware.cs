using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

internal interface ServiceLifecycleAware : IDisposable
{
	void PostConstruct();
}
