using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.Publishing.Administration.DeploymentStatus" /> objects. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DeploymentStatusDictionary : SortedList<string, DeploymentStatus>
{
	/// <summary>Adds a <see cref="T:Microsoft.SharePoint.Publishing.Administration.DeploymentStatus" /> object to the deployment status dictionary.</summary>
	/// <param name="objectStatus">A <see cref="T:Microsoft.SharePoint.Publishing.Administration.DeploymentStatus" /> object.</param>
	public void Add(DeploymentStatus objectStatus)
	{
		CommonUtilities.ConfirmNotNull(objectStatus, "objectStatus");
		if (!string.IsNullOrEmpty(objectStatus.Url))
		{
			Add(objectStatus.Url.ToUpperInvariant(), objectStatus);
		}
		else if (!objectStatus.Id.Equals(Guid.Empty))
		{
			Add(objectStatus.Id.ToString().ToUpperInvariant(), objectStatus);
		}
		else
		{
			ULS.SendTraceTag(896219234u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "The DeploymentStatus doesn't have a valid Id or Url value");
		}
	}

	internal string SerializeToXml()
	{
		Collection<DeploymentStatus> collection = new Collection<DeploymentStatus>();
		foreach (DeploymentStatus value in base.Values)
		{
			collection.Add(value);
		}
		return CommonUtilities.SerializeObjectToXml(collection);
	}

	internal static DeploymentStatusDictionary DeserializeFromXml(string serializedXml)
	{
		DeploymentStatusDictionary deploymentStatusDictionary = new DeploymentStatusDictionary();
		if (!string.IsNullOrEmpty(serializedXml))
		{
			Collection<DeploymentStatus> collection = CommonUtilities.DeserializeObjectFromXml<Collection<DeploymentStatus>>(serializedXml);
			foreach (DeploymentStatus item in collection)
			{
				deploymentStatusDictionary.Add(item);
			}
		}
		return deploymentStatusDictionary;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Publishing.Administration.DeploymentStatusDictionary" /> object.</summary>
	public DeploymentStatusDictionary()
	{
	}
}
