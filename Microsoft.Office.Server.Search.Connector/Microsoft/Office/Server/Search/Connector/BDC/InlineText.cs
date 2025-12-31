using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;

namespace Microsoft.Office.Server.Search.Connector.BDC;

internal class InlineText : IText
{
	private string extension;

	private string contentType;

	private byte[] value;

	public string Extension => extension;

	public string ContentType => contentType;

	public byte[] Contents => value;

	internal InlineText(ITypeDescriptor parentTypeDescriptor, object parentValue)
	{
		foreach (ITypeDescriptor childTypeDescriptor in parentTypeDescriptor.GetChildTypeDescriptors())
		{
			ProcessChildTypeDescriptor(childTypeDescriptor, parentTypeDescriptor, parentValue);
		}
	}

	private void ProcessChildTypeDescriptor(ITypeDescriptor childTd, ITypeDescriptor parentTd, object parentValue)
	{
		if (!string.IsNullOrEmpty(extension) && value != null && !string.IsNullOrEmpty(contentType))
		{
			return;
		}
		IParameter parameter = childTd.GetParameter();
		object obj = parameter.TypeReflector.Get(childTd, parentTd, parentValue);
		if (obj == null)
		{
			return;
		}
		INamedPropertyDictionary properties = childTd.GetProperties();
		if (properties.ContainsKey("TextValue"))
		{
			value = obj as byte[];
			return;
		}
		if (properties.ContainsKey("TextExtension"))
		{
			extension = obj as string;
			if (!string.IsNullOrEmpty(extension))
			{
				extension = extension.Trim();
			}
			return;
		}
		if (properties.ContainsKey("TextContentType"))
		{
			contentType = obj as string;
			return;
		}
		ITypeDescriptorCollection childTypeDescriptors = childTd.GetChildTypeDescriptors();
		foreach (ITypeDescriptor item in childTypeDescriptors)
		{
			ProcessChildTypeDescriptor(item, childTd, obj);
		}
	}
}
