using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Administration;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class MethodInstanceCollection : IEnumerable<MethodInstance>, IEnumerable
{
	private Method method;

	private Entity entity;

	private MethodInstanceType? methodInstanceType;

	private IList<MethodInstance> methodInstances = new List<MethodInstance>(5);

	private AdministrationMetadataCatalog metadataCatalog;

	internal MethodInstanceCollection(Method method, AdministrationMetadataCatalog metadataCatalog)
	{
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		this.metadataCatalog = metadataCatalog;
		this.method = method;
		if (this.method == null)
		{
			throw new ArgumentNullException("method");
		}
	}

	internal MethodInstanceCollection(Entity entity, AdministrationMetadataCatalog metadataCatalog)
	{
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		this.metadataCatalog = metadataCatalog;
		this.entity = entity;
		if (this.entity == null)
		{
			throw new ArgumentNullException("entity");
		}
	}

	internal MethodInstanceCollection(Entity entity, MethodInstanceType methodInstanceType, AdministrationMetadataCatalog metadataCatalog)
	{
		if (metadataCatalog == null)
		{
			throw new ArgumentNullException("metadataCatalog");
		}
		this.metadataCatalog = metadataCatalog;
		this.entity = entity;
		if (this.entity == null)
		{
			throw new ArgumentNullException("entity");
		}
		this.methodInstanceType = methodInstanceType;
	}

	public IEnumerator<MethodInstance> GetEnumerator()
	{
		if (method != null)
		{
			EnsureMethodInstances(method);
		}
		else if (entity != null)
		{
			EnsureMethodInstances(entity);
		}
		return methodInstances.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return ((IEnumerable<MethodInstance>)this).GetEnumerator();
	}

	public MethodInstance Create(string name, bool isCached, TypeDescriptor returnTypeDescriptor, MethodInstanceType type, bool isDefault)
	{
		if (type == MethodInstanceType.AssociationNavigator || type == MethodInstanceType.Associator || type == MethodInstanceType.Disassociator || type == MethodInstanceType.BulkAssociatedIdEnumerator || type == MethodInstanceType.BulkAssociationNavigator)
		{
			throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_MethodInstanceCollectionAdmin_AssociationRequiresSourcesAndDestination"));
		}
		if (method != null)
		{
			return MethodInstance.Create(name, isCached, returnTypeDescriptor, type, isDefault, method, metadataCatalog);
		}
		throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_MethodInstanceCollectionAdmin_MethodMissing"));
	}

	public MethodInstance Create(string name, bool isCached, TypeDescriptor returnTypeDescriptor, MethodInstanceType type, bool isDefault, Method methodToUse)
	{
		if (methodToUse == null)
		{
			throw new ArgumentNullException("methodToUse");
		}
		if (type == MethodInstanceType.AssociationNavigator || type == MethodInstanceType.Associator || type == MethodInstanceType.Disassociator || type == MethodInstanceType.BulkAssociatedIdEnumerator || type == MethodInstanceType.BulkAssociationNavigator)
		{
			throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_MethodInstanceCollectionAdmin_AssociationRequiresSourcesAndDestination"));
		}
		if (methodToUse != null)
		{
			return MethodInstance.Create(name, isCached, returnTypeDescriptor, type, isDefault, methodToUse, metadataCatalog);
		}
		throw new InvalidOperationException(Resources.ResourceManager.GetString("ApplicationRegistry_MethodInstanceCollectionAdmin_MethodFixed"));
	}

	public Association Create(string name, bool isCached, TypeDescriptor returnTypeDescriptor, MethodInstanceType associationType, EntityReference destinationEntityReference, EntityReference[] sourceEntityReferences)
	{
		if (destinationEntityReference == null)
		{
			throw new ArgumentNullException("destinationEntityReference");
		}
		if (sourceEntityReferences == null)
		{
			throw new ArgumentNullException("sourceEntityReferences");
		}
		if (sourceEntityReferences.Length == 0)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_BdcException_ArrayCannotBeEmpty"), "sourceEntityReferences");
		}
		if (associationType == MethodInstanceType.AssociationNavigator && returnTypeDescriptor == null)
		{
			throw new ArgumentNullException("returnTypeDescriptor");
		}
		if (associationType != MethodInstanceType.AssociationNavigator && associationType != MethodInstanceType.Associator && associationType != MethodInstanceType.Disassociator && associationType != MethodInstanceType.BulkAssociatedIdEnumerator && associationType != MethodInstanceType.BulkAssociationNavigator)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_AssociationAdmin_BadStereotype"), "associationType");
		}
		return Association.Create(name, isCached, returnTypeDescriptor, method, associationType, destinationEntityReference, sourceEntityReferences, metadataCatalog);
	}

	private void EnsureMethodInstances(Method forMethod)
	{
		methodInstances.Clear();
		MethodInstanceStruct[] methodInstancesForMethod = metadataCatalog.ServiceApplicationProxy.GetMethodInstancesForMethod(forMethod.Id, forMethod.MetadataCatalog.PartitionId);
		FillMethodInstances(methodInstancesForMethod, methodInstanceType);
	}

	private void EnsureMethodInstances(Entity forEntity)
	{
		methodInstances.Clear();
		MethodInstanceStruct[] methodInstancesForDataClass = metadataCatalog.ServiceApplicationProxy.GetMethodInstancesForDataClass(forEntity.Id, forEntity.MetadataCatalog.PartitionId);
		FillMethodInstances(methodInstancesForDataClass, methodInstanceType);
	}

	private void FillMethodInstances(MethodInstanceStruct[] miStructs, MethodInstanceType? methodInstanceTypeFilter)
	{
		methodInstances.Clear();
		foreach (MethodInstanceStruct methodInstanceStruct in miStructs)
		{
			if (!methodInstanceTypeFilter.HasValue || methodInstanceStruct.MethodInstanceType.Equals(methodInstanceTypeFilter))
			{
				if (methodInstanceStruct is AssociationStruct)
				{
					methodInstances.Add(new Association(methodInstanceStruct.Id, methodInstanceStruct.Name, methodInstanceStruct.IsCached, methodInstanceStruct.ObjectVersion, methodInstanceStruct.MethodId, methodInstanceStruct.ReturnTypeDescriptorId, methodInstanceStruct.MethodInstanceType, metadataCatalog));
				}
				else if (methodInstanceStruct != null)
				{
					methodInstances.Add(new MethodInstance(methodInstanceStruct.Id, methodInstanceStruct.Name, methodInstanceStruct.IsCached, methodInstanceStruct.ObjectVersion, methodInstanceStruct.MethodId, methodInstanceStruct.MethodInstanceType, methodInstanceStruct.ReturnTypeDescriptorId, methodInstanceStruct.IsDefault, metadataCatalog));
				}
			}
		}
	}
}
