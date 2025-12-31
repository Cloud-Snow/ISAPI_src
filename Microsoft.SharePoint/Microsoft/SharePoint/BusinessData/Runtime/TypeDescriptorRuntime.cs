using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class TypeDescriptorRuntime
{
	private static TypeDescriptorRuntime instance;

	private static object sync = new object();

	public static TypeDescriptorRuntime Instance
	{
		get
		{
			if (instance == null)
			{
				lock (sync)
				{
					if (instance == null)
					{
						instance = new TypeDescriptorRuntime();
					}
				}
			}
			return instance;
		}
	}

	protected TypeDescriptorRuntime()
	{
	}

	public TypeDescriptorCollection GetTypeDescriptorsWithIdentifiers(ITypeDescriptor thisTypeDescriptor)
	{
		TypeDescriptorCollection typeDescriptorCollection = new TypeDescriptorCollection();
		if (thisTypeDescriptor.ContainsIdentifier)
		{
			GetTypeDescriptorsWithIdentifiers(thisTypeDescriptor, typeDescriptorCollection, 0u);
		}
		return typeDescriptorCollection;
	}

	protected void GetTypeDescriptorsWithIdentifiers(ITypeDescriptor root, TypeDescriptorCollection collector, uint recursionLevel)
	{
		if (recursionLevel > 20)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MaxTypeDescriptorNestingLevel_Exceeded"), new object[2] { root.Id, 20u }), root, "ParentTypeDescriptorId", ExceptionHelper.Instance);
		}
		if (!root.ContainsIdentifier)
		{
			return;
		}
		if (root.IsIdentifierSet)
		{
			collector.Add(root);
		}
		foreach (ITypeDescriptor childTypeDescriptor in root.GetChildTypeDescriptors())
		{
			if (childTypeDescriptor.ContainsIdentifier)
			{
				GetTypeDescriptorsWithIdentifiers(childTypeDescriptor, collector, recursionLevel + 1);
			}
		}
	}

	public TypeDescriptorCollection GetTypeDescriptorsRecursive(ITypeDescriptor thisTypeDescriptor)
	{
		TypeDescriptorCollection typeDescriptorCollection = new TypeDescriptorCollection();
		GetTypeDescriptorsRecursive(null, thisTypeDescriptor, typeDescriptorCollection, 0u);
		return typeDescriptorCollection;
	}

	public TypeDescriptorCollection GetTypeDescriptorsRecursive(ITypeDescriptor thisTypeDescriptor, Microsoft.SharePoint.BusinessData.MetadataModel.Filter constraint)
	{
		TypeDescriptorCollection typeDescriptorCollection = new TypeDescriptorCollection();
		GetTypeDescriptorsRecursive(constraint, thisTypeDescriptor, typeDescriptorCollection, 0u);
		return typeDescriptorCollection;
	}

	protected void GetTypeDescriptorsRecursive(Microsoft.SharePoint.BusinessData.MetadataModel.Filter constraint, ITypeDescriptor root, TypeDescriptorCollection collector, uint recursionLevel)
	{
		if (recursionLevel > 20)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_MaxTypeDescriptorNestingLevel_Exceeded"), new object[2] { root.Id, 20u }), root, "ParentTypeDescriptorId", ExceptionHelper.Instance);
		}
		if (constraint != null)
		{
			if (constraint(root))
			{
				collector.Add(root);
			}
		}
		else
		{
			collector.Add(root);
		}
		foreach (ITypeDescriptor childTypeDescriptor in root.GetChildTypeDescriptors())
		{
			GetTypeDescriptorsRecursive(constraint, childTypeDescriptor, collector, recursionLevel + 1);
		}
	}
}
