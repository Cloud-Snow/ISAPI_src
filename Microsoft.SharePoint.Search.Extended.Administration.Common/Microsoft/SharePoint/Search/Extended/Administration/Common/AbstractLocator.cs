using System;
using System.Configuration;

namespace Microsoft.SharePoint.Search.Extended.Administration.Common;

internal abstract class AbstractLocator : IDisposable
{
	public Configuration Configuration { get; private set; }

	public string EndPointName { get; private set; }

	protected AbstractLocator(Configuration configuration, string endPointName)
	{
		Configuration = configuration;
		EndPointName = endPointName;
	}

	public abstract void Dispose();
}
