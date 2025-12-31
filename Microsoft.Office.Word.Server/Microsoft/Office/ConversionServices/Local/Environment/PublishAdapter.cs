using System;
using System.IO;
using Microsoft.Office.Web.Common.EnvironmentAdapters;

namespace Microsoft.Office.ConversionServices.Local.Environment;

internal sealed class PublishAdapter : IPublishAdapter
{
	internal PublishAdapter()
	{
	}

	IAsyncResult IPublishAdapter.BeginWritePublishPackage(BaseDocument doc, string manifestMetadata, PublishFormat format, int version, Stream inputStream, AsyncCallback callback, object state)
	{
		Log.ShipAssertTag(1832021347u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IPublishAdapter.EndWritePublishPackage(IAsyncResult asyncResult)
	{
		Log.ShipAssertTag(1832021348u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}

	void IPublishAdapter.ReportPublishFailed(BaseDocument doc, PublishFormat format, int version)
	{
		Log.ShipAssertTag(1832021349u, Log.Category.Generic, false, "Unimplemented method called");
		throw new NotImplementedException();
	}
}
