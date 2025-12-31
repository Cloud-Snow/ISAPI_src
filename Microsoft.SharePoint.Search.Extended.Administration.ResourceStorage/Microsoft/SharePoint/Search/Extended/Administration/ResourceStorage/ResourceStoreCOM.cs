using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage;

[ClassInterface(ClassInterfaceType.None)]
[ComVisible(true)]
[Guid("D01D996C-D457-4bb4-8878-CA311D066379")]
[ProgId("Microsoft.SharePoint.Search.Extended.Administration.ResourceStorage.ResourceStoreCOM")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ResourceStoreCOM : IResourceStoreCOM
{
	private ResourceStore resourceStore;

	private string errorMessage = "";

	public bool InitUri(string uri)
	{
		return evaluate(() => Init(new ResourceStorageContext(uri)));
	}

	public bool InitDefault()
	{
		return evaluate(() => Init(new ResourceStorageContext()));
	}

	private bool Init(ResourceStorageContext context)
	{
		resourceStore = context.ResourceStore;
		return true;
	}

	public bool Upload(string resourcePath, byte[] data)
	{
		MemoryStream ms = new MemoryStream(data);
		try
		{
			return evaluate(delegate
			{
				resourceStore.Upload(resourcePath, ms);
			});
		}
		finally
		{
			if (ms != null)
			{
				((IDisposable)ms).Dispose();
			}
		}
	}

	public byte[] Download(string resourcePath)
	{
		return evaluate(delegate
		{
			using Stream stream = resourceStore.Download(resourcePath);
			using MemoryStream memoryStream = new MemoryStream();
			byte[] array = new byte[4096];
			int count;
			while ((count = stream.Read(array, 0, array.Length)) != 0)
			{
				memoryStream.Write(array, 0, count);
			}
			return memoryStream.ToArray();
		});
	}

	public bool Delete(string resourcePath)
	{
		return evaluate(delegate
		{
			resourceStore.Delete(resourcePath);
		});
	}

	public int Exists(string resourcePath)
	{
		return evaluate(() => resourceStore.Exists(resourcePath) ? 1 : 2);
	}

	public string ListResourcesXML(string resourcePath)
	{
		IList<ResourceInfo> list = evaluate(() => resourceStore.ListResources(resourcePath));
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append("<?xml version=\"1.0\" encoding=\"utf-8\" ?><resources>");
		if (list != null)
		{
			foreach (ResourceInfo item in list)
			{
				stringBuilder.AppendFormat("<resource name=\"{0}\" modifiedtime=\"{1}\" type=\"{2}\" path=\"{3}\"/>", SecurityElement.Escape(item.ResourceName), SecurityElement.Escape(item.ModifiedTimeStamp.Ticks.ToString()), SecurityElement.Escape(item.ResourceType), SecurityElement.Escape(item.Path));
			}
		}
		stringBuilder.Append("</resources>");
		return stringBuilder.ToString();
	}

	public long GetTimeStamp(string resourcePath)
	{
		return evaluate(() => resourceStore.GetTimeStamp(resourcePath).Ticks);
	}

	public void Dispose()
	{
	}

	public string GetErrorMessage()
	{
		return errorMessage;
	}

	private bool evaluate(Action target)
	{
		try
		{
			target();
			return true;
		}
		catch (Exception ex)
		{
			errorMessage = ex.GetType().FullName + ": " + ex.Message;
			return false;
		}
	}

	private T evaluate<T>(Func<T> target)
	{
		try
		{
			return target();
		}
		catch (Exception ex)
		{
			errorMessage = ex.GetType().FullName + ": " + ex.Message;
			return default(T);
		}
	}
}
