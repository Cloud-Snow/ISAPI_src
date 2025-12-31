using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Runtime;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class StreamableFieldDescriptor : IStreamableFieldDescriptor
{
	private IMethodInstance streamAccessor;

	public string StreamAccessorName => streamAccessor.Name;

	public string MimeType
	{
		get
		{
			INamedPropertyDictionary properties = streamAccessor.GetProperties();
			if (properties.ContainsKey("MimeType"))
			{
				object obj = properties["MimeType"];
				if (obj is string text)
				{
					return text.Trim();
				}
			}
			throw new MissingMetadataPropertyException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_StreamableFieldDescriptor_BadMimeType"), streamAccessor.Name, streamAccessor.GetMethod().GetDataClass().Name, streamAccessor.GetMethod().GetDataClass().Namespace, streamAccessor.MethodInstanceType.ToString(), "MimeType"), streamAccessor.GetType(), ExceptionHelper.Instance);
		}
	}

	public bool HasMimeType
	{
		get
		{
			INamedPropertyDictionary properties = streamAccessor.GetProperties();
			string text = null;
			if (properties.ContainsKey("MimeType"))
			{
				object obj = properties["MimeType"];
				text = obj as string;
			}
			return !string.IsNullOrEmpty((text != null) ? text.Trim() : text);
		}
	}

	internal StreamableFieldDescriptor(IMethodInstance streamAccessor)
	{
		if (streamAccessor == null)
		{
			throw new ArgumentNullException("streamAccessor");
		}
		if (streamAccessor.MethodInstanceType != MethodInstanceType.StreamAccessor)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_StreamableField_WrongStereotype"), new object[1] { streamAccessor.MethodInstanceType.ToString() }), "streamAccessor");
		}
		this.streamAccessor = streamAccessor;
	}
}
