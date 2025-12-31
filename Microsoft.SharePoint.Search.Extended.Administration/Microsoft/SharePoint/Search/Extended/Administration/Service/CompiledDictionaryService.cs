using System;
using System.Collections.Generic;
using System.ServiceModel;
using Microsoft.SharePoint.Search.Extended.Administration.Exceptions;

namespace Microsoft.SharePoint.Search.Extended.Administration.Service;

[ServiceContract(Namespace = "http://Microsoft.SharePoint.Search.Extended.Administration")]
internal interface CompiledDictionaryService
{
	[FaultContract(typeof(AdminExceptionWCF))]
	[OperationContract]
	Uri CreateCompiledDictionary(string name, IEnumerable<KeyValuePair<string, string>> input);
}
