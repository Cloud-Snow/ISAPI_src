using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Directory;
using Microsoft.Office.Server.Utilities;
using Microsoft.Online.ServiceExtensions.ExtensibilitySchema;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.SPOnlineProvisioning;

namespace Microsoft.Office.Server.UserProfiles;

internal class TenantInstanceInfo
{
	internal Guid InstanceId { get; private set; }

	internal string MySiteHostUrl { get; private set; }

	private TenantInstanceInfo()
	{
	}

	internal static IList<Microsoft.Office.Server.UserProfiles.TenantInstanceInfo> LoadTenantInstanceInfos(Guid siteSubscriptionId)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("LoadTenantInstanceInfos", TaggingUtilities.ReserveTag(8439371u), TaggingUtilities.ReserveTag(8439372u), TaggingUtilities.ReserveTag(8439373u), SPLogType.Diagnostic);
		try
		{
			if (SPServiceContext.Current == null)
			{
				ULS.SendTraceTag(8439374u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SPServiceContext.Current is null");
				throw new InvalidOperationException("SPServiceContext.Current is null");
			}
			if (SPServiceContext.Current.SiteSubscriptionId.Id != siteSubscriptionId)
			{
				string text = string.Format(CultureInfo.CurrentCulture, "[SPServiceContext.Current.SiteSubscriptionId.Id={0}] is different that the requested tenant [SiteSubscriptionId={1}]", new object[2]
				{
					SPServiceContext.Current.SiteSubscriptionId.Id,
					siteSubscriptionId
				});
				ULS.SendTraceTag(8439375u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
				throw new InvalidOperationException(text);
			}
			DirectorySession directorySession = new DirectorySession();
			TenantRequestSchema tenantRequestSchema = new TenantRequestSchema();
			tenantRequestSchema.Properties.Add(Tenant.BuiltInSchema.Properties.ServiceInfo);
			Tenant tenant = directorySession.GetTenant(tenantRequestSchema);
			if (tenant.GetProperty(Tenant.BuiltInSchema.Properties.ServiceInfo) is Microsoft.Office.Server.Directory.PropertyCollection propertyCollection)
			{
				IEnumerable<Microsoft.Office.Server.UserProfiles.TenantInstanceInfo> source = from serviceInfo in propertyCollection.GetValues<ServiceInfo>()
					where Microsoft.Office.Server.UserProfiles.ServiceInfoHelper.IsSharePointInstanceServiceInfo(serviceInfo)
					select LoadFrom(serviceInfo);
				sPReliabilityMonitor.Success();
				return source.ToList();
			}
			sPReliabilityMonitor.UnexpectedFailure("Tenant.ServiceInfo collection is null.");
			return new List<Microsoft.Office.Server.UserProfiles.TenantInstanceInfo>();
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			throw;
		}
	}

	internal static Microsoft.Office.Server.UserProfiles.TenantInstanceInfo LoadFrom(ServiceInfo serviceInfo)
	{
		if (serviceInfo == null)
		{
			throw new ArgumentNullException("serviceInfo");
		}
		ServiceExtension value = null;
		foreach (string serviceElement in serviceInfo.ServiceElements)
		{
			if (Microsoft.Office.Server.UserProfiles.ServiceInfoHelper.TryDeserialize<ServiceExtension>(serviceElement, out value))
			{
				return LoadFrom(value);
			}
		}
		throw new InvalidDataException("Could not deserialize ServiceExtension from the ServiceInfo.ServiceElements.");
	}

	internal static Microsoft.Office.Server.UserProfiles.TenantInstanceInfo LoadFrom(ServiceExtension serviceExtension)
	{
		Microsoft.Office.Server.UserProfiles.TenantInstanceInfo tenantInstanceInfo = new Microsoft.Office.Server.UserProfiles.TenantInstanceInfo();
		IDictionary<string, ServiceParameterType> dictionary = Microsoft.Office.Server.UserProfiles.ServiceInfoHelper.LoadServiceParameters(serviceExtension);
		if (dictionary.TryGetValue(ServiceParameter.InstanceId.ToString(), out var value))
		{
			tenantInstanceInfo.InstanceId = Guid.Parse(value.Value);
		}
		tenantInstanceInfo.MySiteHostUrl = dictionary[ServiceParameter.SPO_MySiteHostUrl.ToString()].Value;
		return tenantInstanceInfo;
	}
}
