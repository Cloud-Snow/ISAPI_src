using System;
using Microsoft.Ceres.External.ContentApi;
using Microsoft.Ceres.External.ContentApi.DocumentFeeder;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.TenantMapping.TenantMove;

internal sealed class ContentApiDocumentFeeder : Microsoft.Office.Server.Search.TenantMapping.TenantMove.IDocumentFeeder, IDisposable
{
	private readonly Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor ssaAccessor;

	private DocumentFeeder feeder;

	private EventHandler<DocumentCallback> successHandler;

	private EventHandler<DocumentCallback> failureHandler;

	public ContentApiDocumentFeeder(Microsoft.Office.Server.Search.Administration.ISearchServiceApplicationAccessor ssaAccessor)
	{
		this.ssaAccessor = ssaAccessor;
	}

	public void SetCallbackHandlers(EventHandler<DocumentCallback> success, EventHandler<DocumentCallback> failure)
	{
		failureHandler = failure;
		successHandler = success;
		if (feeder != null)
		{
			RegisterCallbackHandlers();
		}
	}

	public void Submit(Document document)
	{
		if (feeder == null)
		{
			SetupFeeder();
		}
		feeder.SubmitDocument(document);
	}

	private void SetupFeeder()
	{
		string connectorProperty = ssaAccessor.SearchApi.GetConnectorProperty("ContentDistributor");
		ULS.SendTraceTag(4030988u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Tenant partioning: Initializing delete flow to: " + connectorProperty);
		DocumentFeederOptions options = new DocumentFeederOptions(connectorProperty.Split(','), "Microsoft.DeleteTenantFromIndexSystemFlow");
		feeder = new DocumentFeeder(options);
		RegisterCallbackHandlers();
	}

	private void RegisterCallbackHandlers()
	{
		if (successHandler != null)
		{
			feeder.CompletedCallbackHandlers += successHandler;
		}
		if (failureHandler != null)
		{
			feeder.FailedCallbackHandlers += failureHandler;
		}
	}

	public void Dispose()
	{
		if (feeder != null)
		{
			feeder.Dispose();
			feeder = null;
		}
	}
}
