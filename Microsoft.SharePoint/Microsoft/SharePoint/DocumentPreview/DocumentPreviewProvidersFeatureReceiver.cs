using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.DocumentPreview;

internal sealed class DocumentPreviewProvidersFeatureReceiver : SPFeatureReceiver
{
	private static readonly Type MetroDocumentPreviewProviderType = typeof(MetroPreviewAlternateStreamProvider);

	private static readonly Type ExcelAlternateStreamProviderType = typeof(ExcelPreviewAlternateStreamProvider);

	private static readonly Type PDFAlternateStreamProviderType = typeof(PDFPreviewAlternateStreamProvider);

	private static readonly Type PowerPointMultiSlidePreviewAlternateStreamProviderType = typeof(PowerPointMultiSlidePreviewAlternateStreamProvider);

	private static readonly Type ImageThumbnailAlternateStreamProviderType = typeof(ImageThumbnailAlternateStreamProvider);

	internal static readonly Dictionary<string, Func<SPAlternateStreamProvider>> OldDefaultPreviewProviders = new[]
	{
		new
		{
			ext = "docm",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "dotm",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "dotx",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "docx",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "pdf",
			constructor = (Func<SPAlternateStreamProvider>)CreatePDFPreviewAlternateStreamProvider
		},
		new
		{
			ext = "pptm",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "pptx",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "potm",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "potx",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "ppsm",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "ppsx",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "xlsm",
			constructor = (Func<SPAlternateStreamProvider>)CreateExcelPreviewAlternateStreamProvider
		},
		new
		{
			ext = "xlsx",
			constructor = (Func<SPAlternateStreamProvider>)CreateExcelPreviewAlternateStreamProvider
		}
	}.ToDictionary(arg => arg.ext, arg => arg.constructor);

	internal static readonly Dictionary<string, Func<SPAlternateStreamProvider>> DefaultPreviewProviders = new[]
	{
		new
		{
			ext = "docm",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "docx",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "dotx",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "dotm",
			constructor = (Func<SPAlternateStreamProvider>)CreateMetroPreviewAlternateStreamProvider
		},
		new
		{
			ext = "bmp",
			constructor = (Func<SPAlternateStreamProvider>)CreateImageThumbnailAlternateStreamProvider
		},
		new
		{
			ext = "jpg",
			constructor = (Func<SPAlternateStreamProvider>)CreateImageThumbnailAlternateStreamProvider
		},
		new
		{
			ext = "jpeg",
			constructor = (Func<SPAlternateStreamProvider>)CreateImageThumbnailAlternateStreamProvider
		},
		new
		{
			ext = "tiff",
			constructor = (Func<SPAlternateStreamProvider>)CreateImageThumbnailAlternateStreamProvider
		},
		new
		{
			ext = "tif",
			constructor = (Func<SPAlternateStreamProvider>)CreateImageThumbnailAlternateStreamProvider
		},
		new
		{
			ext = "png",
			constructor = (Func<SPAlternateStreamProvider>)CreateImageThumbnailAlternateStreamProvider
		},
		new
		{
			ext = "gif",
			constructor = (Func<SPAlternateStreamProvider>)CreateImageThumbnailAlternateStreamProvider
		},
		new
		{
			ext = "emf",
			constructor = (Func<SPAlternateStreamProvider>)CreateImageThumbnailAlternateStreamProvider
		},
		new
		{
			ext = "wmf",
			constructor = (Func<SPAlternateStreamProvider>)CreateImageThumbnailAlternateStreamProvider
		},
		new
		{
			ext = "pdf",
			constructor = (Func<SPAlternateStreamProvider>)CreatePDFPreviewAlternateStreamProvider
		},
		new
		{
			ext = "pptm",
			constructor = (Func<SPAlternateStreamProvider>)CreatePowerPointMultiSlidePreviewAlternateStreamProvider
		},
		new
		{
			ext = "pptx",
			constructor = (Func<SPAlternateStreamProvider>)CreatePowerPointMultiSlidePreviewAlternateStreamProvider
		},
		new
		{
			ext = "potm",
			constructor = (Func<SPAlternateStreamProvider>)CreatePowerPointMultiSlidePreviewAlternateStreamProvider
		},
		new
		{
			ext = "potx",
			constructor = (Func<SPAlternateStreamProvider>)CreatePowerPointMultiSlidePreviewAlternateStreamProvider
		},
		new
		{
			ext = "ppsm",
			constructor = (Func<SPAlternateStreamProvider>)CreatePowerPointMultiSlidePreviewAlternateStreamProvider
		},
		new
		{
			ext = "ppsx",
			constructor = (Func<SPAlternateStreamProvider>)CreatePowerPointMultiSlidePreviewAlternateStreamProvider
		},
		new
		{
			ext = "xlsm",
			constructor = (Func<SPAlternateStreamProvider>)CreateExcelPreviewAlternateStreamProvider
		},
		new
		{
			ext = "xlsx",
			constructor = (Func<SPAlternateStreamProvider>)CreateExcelPreviewAlternateStreamProvider
		}
	}.ToDictionary(arg => arg.ext, arg => arg.constructor);

	public override void FeatureActivated(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		ULS.SendTraceTag(5248847u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "DocumentPreviewProvidersFeatureReceiver::FeatureActivated");
		List<KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider>> providers = GetProviders();
		SPWebService webService = properties.Feature.Parent as SPWebService;
		RegisterOOBAlternateStreamProviders(webService, providers);
		base.FeatureActivated(properties);
	}

	public override void FeatureDeactivating(SPFeatureReceiverProperties properties)
	{
		if (properties == null)
		{
			throw new ArgumentNullException("properties");
		}
		ULS.SendTraceTag(5248848u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "DocumentPreviewProvidersFeatureReceiver::FeatureDeactivating");
		List<KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider>> providers = GetProviders();
		SPWebService webService = properties.Feature.Parent as SPWebService;
		UnregisterOOBAlternateStreamProviders(webService, providers);
		base.FeatureDeactivating(properties);
	}

	internal static void RegisterOOBAlternateStreamProviders(SPWebService webService, IList<KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider>> providers)
	{
		ULS.SendTraceTag(6107282u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "DocumentPreviewProvidersFeatureReceiver::RegisterOOBAlternateStreamProviders, registering {0} providers", providers.Count);
		foreach (KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider> provider in providers)
		{
			if (!webService.AlternateStreamProviders.ContainsKey(provider.Key))
			{
				webService.AlternateStreamProviders[provider.Key] = provider.Value;
			}
		}
		webService.Update();
	}

	internal static void UnregisterOOBAlternateStreamProviders(SPWebService webService, IList<KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider>> providers)
	{
		ULS.SendTraceTag(6107283u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "DocumentPreviewProvidersFeatureReceiver::RegisterOOBAlternateStreamProviders, unregistering {0} providers", providers.Count);
		foreach (KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider> provider in providers)
		{
			if (webService.AlternateStreamProviders.ContainsKey(provider.Key))
			{
				webService.AlternateStreamProviders.Remove(provider.Key);
			}
		}
		webService.Update();
	}

	internal static List<KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider>> GetOldProviders()
	{
		return OldDefaultPreviewProviders.Select((KeyValuePair<string, Func<SPAlternateStreamProvider>> pair) => new KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider>(new SPAlternateStreamProviderKey(pair.Key, "74508fd7-9820-49b3-9c40-d4047c957104"), pair.Value())).ToList();
	}

	internal static List<KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider>> GetProviders()
	{
		return DefaultPreviewProviders.Select((KeyValuePair<string, Func<SPAlternateStreamProvider>> pair) => new KeyValuePair<SPAlternateStreamProviderKey, SPAlternateStreamProvider>(new SPAlternateStreamProviderKey(pair.Key, "74508fd7-9820-49b3-9c40-d4047c957104"), pair.Value())).ToList();
	}

	private static SPAlternateStreamProvider CreateExcelPreviewAlternateStreamProvider()
	{
		return new SPAlternateStreamProvider(ExcelAlternateStreamProviderType.Assembly.FullName, ExcelAlternateStreamProviderType.FullName, ExcelPreviewAlternateStreamProvider.Version, canFallBack: false);
	}

	private static SPAlternateStreamProvider CreateMetroPreviewAlternateStreamProvider()
	{
		return new SPAlternateStreamProvider(MetroDocumentPreviewProviderType.Assembly.FullName, MetroDocumentPreviewProviderType.FullName, MetroPreviewAlternateStreamProvider.Version, canFallBack: true);
	}

	private static SPAlternateStreamProvider CreatePowerPointMultiSlidePreviewAlternateStreamProvider()
	{
		return new SPAlternateStreamProvider(PowerPointMultiSlidePreviewAlternateStreamProviderType.Assembly.FullName, PowerPointMultiSlidePreviewAlternateStreamProviderType.FullName, 1, canFallBack: true, supportsMultipleStreams: true);
	}

	private static SPAlternateStreamProvider CreatePDFPreviewAlternateStreamProvider()
	{
		return new SPAlternateStreamProvider(PDFAlternateStreamProviderType.Assembly.FullName, PDFAlternateStreamProviderType.FullName, PDFPreviewAlternateStreamProvider.Version, canFallBack: false);
	}

	private static SPAlternateStreamProvider CreateImageThumbnailAlternateStreamProvider()
	{
		return new SPAlternateStreamProvider(ImageThumbnailAlternateStreamProviderType.Assembly.FullName, ImageThumbnailAlternateStreamProviderType.FullName, ImageThumbnailAlternateStreamProvider.Version, canFallBack: true);
	}
}
