using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ResourceStore
{
	void Upload(string path, Stream resource);

	Stream Download(string path);

	void Delete(string path);

	DateTime GetTimeStamp(string path);

	bool Exists(string path);

	IList<ResourceInfo> ListResources(string path);
}
