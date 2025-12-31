using System;
using System.Collections.Generic;
using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Marketplace.OfficeProxy;

internal class SPAppInstanceMetadata : SPStorefrontData
{
	public int InstanceStatus
	{
		get
		{
			return SPStorefrontData.ToIntIfNotNullWithDefault(GetPropertyValue("InstanceStatus"), -1);
		}
		set
		{
			SetPropertyValue("InstanceStatus", value);
		}
	}

	public Guid Id
	{
		get
		{
			return SPStorefrontData.ToGuid(GetPropertyValue("ID"));
		}
		set
		{
			SetGuidPropertyValue("ID", value);
		}
	}

	public bool IsDownloadInvalidated
	{
		get
		{
			return SPStorefrontData.ToBool(GetPropertyValue("IsDownloadInvalidated"));
		}
		set
		{
			SetBoolPropertyValue("IsDownloadInvalidated", value);
		}
	}

	public SPAppInstanceMetadata(Dictionary<string, object> appProperties)
		: base(appProperties)
	{
	}

	public SPAppInstanceMetadata()
	{
	}

	public static SPAppInstanceMetadata Create(SPAppInstance instance)
	{
		SPAppInstanceMetadata sPAppInstanceMetadata = new SPAppInstanceMetadata(new Dictionary<string, object>());
		sPAppInstanceMetadata.InstanceStatus = (int)instance.Status;
		sPAppInstanceMetadata.Id = instance.Id;
		sPAppInstanceMetadata.IsDownloadInvalidated = instance.App.IsDownloadInvalidated;
		return sPAppInstanceMetadata;
	}
}
