using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Service;
using Microsoft.SharePoint.Search.Extended.Administration.WCFClient;

namespace Microsoft.SharePoint.Search.Extended.Administration.Linguistics;

internal class CompiledDictionaryManagerImpl : ServiceClient<ServiceLocator<CompiledDictionaryService>, CompiledDictionaryService>, CompiledDictionaryManager
{
	public CompiledDictionaryManagerImpl(ServiceLocator<CompiledDictionaryService> serviceLocator)
		: base(serviceLocator)
	{
	}

	public Uri Create(string name, IEnumerable<KeyValuePair<string, string>> input)
	{
		if (name == null)
		{
			throw new ArgumentNullException("The name cannot be null");
		}
		return interceptor.Execute(() => base.Service.CreateCompiledDictionary(name, input));
	}
}
