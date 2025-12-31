using System;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

internal class ResourceInfoImpl : ResourceInfo
{
	public string ResourceName { get; set; }

	public string ResourceType { get; set; }

	public DateTime ModifiedTimeStamp { get; set; }

	public string Path { get; set; }

	public ResourceInfoImpl(string name, string type, DateTime time, string path)
	{
		ResourceName = name;
		ResourceType = type;
		ModifiedTimeStamp = time;
		Path = path;
	}
}
