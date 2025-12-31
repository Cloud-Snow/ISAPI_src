using System;
using System.Collections.Generic;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.Offlining;

namespace Microsoft.SharePoint.BusinessData.Infrastructure;

internal class IdentifierProvider
{
	private object[] args;

	private IMethod method;

	private IParameterCollection parameters;

	private IEntity entity;

	public IdentifierProvider(object[] args, IParameterCollection parameters)
	{
		if (parameters.Count == 0)
		{
			throw new ArgumentException(Resources.ResourceManager.GetString("ApplicationRegistry_IdentifierProvider_InternalError1"));
		}
		entity = parameters[0].GetMethod().GetDataClass() as IEntity;
		this.args = args;
		this.parameters = parameters;
		method = parameters[0].GetMethod();
	}

	public IdentifierProvider(object[] args, IParameter parameter, IEntity entity)
	{
		ParameterCollection parameterCollection = new ParameterCollection(1) { parameter };
		method = parameter.GetMethod();
		this.entity = entity;
		this.args = args;
		parameters = parameterCollection;
	}

	public CompositeIdentifier GetPrimaryIdentifier()
	{
		Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] tds = BuildCandidateIdentifierTypeDescriptors((ITypeDescriptor candidate) => !candidate.IsAssociationSet && candidate.IsIdentifierSet && candidate.GetIdentifier().GetEntity().Id == entity.Id);
		return new CompositeIdentifier(tds, entity, parameters, args, method, null);
	}

	public CompositeIdentifier GetPrimaryIdentifier(IEntity targetEntity)
	{
		Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] tds = BuildCandidateIdentifierTypeDescriptors((ITypeDescriptor candidate) => !candidate.IsAssociationSet && candidate.IsIdentifierSet && candidate.GetIdentifier().GetEntity().Id == targetEntity.Id);
		return new CompositeIdentifier(tds, targetEntity, parameters, args, method, null);
	}

	public CompositeIdentifier GetPrimaryIdentifierForMethodInstanceReturnTypeDescriptor(IMethodInstance mi)
	{
		Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] array = new Pair<ITypeDescriptor, IList<ITypeDescriptor>>[args.Length];
		ITypeDescriptor typeDescriptor = mi.GetReturnTypeDescriptor();
		if (typeDescriptor.IsCollection && !typeDescriptor.IsLeaf())
		{
			typeDescriptor = typeDescriptor.GetChildTypeDescriptors()[0];
		}
		IParameter parameter = typeDescriptor.GetParameter();
		ref Pair<ITypeDescriptor, IList<ITypeDescriptor>> reference = ref array[parameter.OrdinalNumber];
		reference = new Pair<ITypeDescriptor, IList<ITypeDescriptor>>(typeDescriptor, new List<ITypeDescriptor>(3));
		if (typeDescriptor.ContainsIdentifier)
		{
			ITypeDescriptorInternal typeDescriptorInternal = typeDescriptor as ITypeDescriptorInternal;
			ITypeDescriptorCollection typeDescriptorsRecursive = typeDescriptorInternal.GetTypeDescriptorsRecursive((ITypeDescriptor candidate) => candidate.IsIdentifierSet && candidate.GetIdentifier().GetEntity().Id == entity.Id);
			foreach (ITypeDescriptor item in typeDescriptorsRecursive)
			{
				array[parameter.OrdinalNumber].Second.Add(item);
			}
		}
		return new CompositeIdentifier(array, entity, parameters, args, method, null);
	}

	public IDictionary<IEntity, CompositeIdentifier> GetForeignCompositeIdentifiersForMethodInstanceReturnTypeDescriptor(IMethodInstance mi, IList<IEntityInstance> sourceEntityInstances, IAssociation association)
	{
		IDictionary<IEntity, CompositeIdentifier> cidsByEntity = new Dictionary<IEntity, CompositeIdentifier>();
		foreach (IEntityInstance sourceEntityInstance in sourceEntityInstances)
		{
			cidsByEntity[sourceEntityInstance.Entity] = null;
		}
		Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] array = new Pair<ITypeDescriptor, IList<ITypeDescriptor>>[args.Length];
		ITypeDescriptor typeDescriptor = mi.GetReturnTypeDescriptor();
		if (typeDescriptor.IsCollection && !typeDescriptor.IsLeaf())
		{
			typeDescriptor = typeDescriptor.GetChildTypeDescriptors()[0];
		}
		IParameter parameter = typeDescriptor.GetParameter();
		ref Pair<ITypeDescriptor, IList<ITypeDescriptor>> reference = ref array[parameter.OrdinalNumber];
		reference = new Pair<ITypeDescriptor, IList<ITypeDescriptor>>(typeDescriptor, new List<ITypeDescriptor>(3));
		if (typeDescriptor.ContainsIdentifier)
		{
			ITypeDescriptorInternal typeDescriptorInternal = typeDescriptor as ITypeDescriptorInternal;
			AssociationInfo associationInfo = new AssociationInfo(association);
			ITypeDescriptorCollection typeDescriptorsRecursive = typeDescriptorInternal.GetTypeDescriptorsRecursive((ITypeDescriptor candidate) => candidate.IsIdentifierSet && candidate.IsAssociationSet && associationInfo.IsSameAssociation(candidate.GetAssociation()) && cidsByEntity.ContainsKey(candidate.GetIdentifier().GetEntity()));
			foreach (ITypeDescriptor item in typeDescriptorsRecursive)
			{
				array[parameter.OrdinalNumber].Second.Add(item);
			}
		}
		foreach (IEntityInstance sourceEntityInstance2 in sourceEntityInstances)
		{
			cidsByEntity[sourceEntityInstance2.Entity] = new CompositeIdentifier(array, sourceEntityInstance2.Entity, parameters, args, method, association);
		}
		return cidsByEntity;
	}

	public CompositeIdentifier GetForeignIdentifier(IEntity foreignEntity, IAssociation association)
	{
		AssociationInfo associationInfo = new AssociationInfo(association);
		Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] tds = BuildCandidateIdentifierTypeDescriptors((ITypeDescriptor candidate) => candidate.IsIdentifierSet && candidate.IsAssociationSet && associationInfo.IsSameAssociation(candidate.GetAssociation()) && candidate.GetIdentifier().GetEntity().Id == foreignEntity.Id);
		return new CompositeIdentifier(tds, foreignEntity, parameters, args, method, association);
	}

	public IDictionary<IEntity, CompositeIdentifier> GetForeignCompositeIdentifiers(IList<IEntityInstance> sourceEntityInstances, IAssociation association)
	{
		IDictionary<IEntity, CompositeIdentifier> cidsByEntity = new Dictionary<IEntity, CompositeIdentifier>();
		foreach (IEntityInstance sourceEntityInstance in sourceEntityInstances)
		{
			cidsByEntity[sourceEntityInstance.Entity] = null;
		}
		AssociationInfo associationInfo = new AssociationInfo(association);
		Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] tds = BuildCandidateIdentifierTypeDescriptors((ITypeDescriptor candidate) => candidate.IsIdentifierSet && candidate.IsAssociationSet && associationInfo.IsSameAssociation(candidate.GetAssociation()) && cidsByEntity.ContainsKey(candidate.GetIdentifier().GetEntity()));
		foreach (IEntityInstance sourceEntityInstance2 in sourceEntityInstances)
		{
			cidsByEntity[sourceEntityInstance2.Entity] = new CompositeIdentifier(tds, sourceEntityInstance2.Entity, parameters, args, method, association);
		}
		return cidsByEntity;
	}

	public IDictionary<IEntity, CompositeIdentifier> GetForeignCompositeIdentifiers(IEnumerable<Pair<IEntity, Identity>> sourceEntities, IAssociation association)
	{
		IDictionary<IEntity, CompositeIdentifier> cidsByEntity = new Dictionary<IEntity, CompositeIdentifier>();
		foreach (Pair<IEntity, Identity> sourceEntity in sourceEntities)
		{
			cidsByEntity[sourceEntity.First] = null;
		}
		AssociationInfo associationInfo = new AssociationInfo(association);
		Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] tds = BuildCandidateIdentifierTypeDescriptors((ITypeDescriptor candidate) => candidate.IsIdentifierSet && candidate.IsAssociationSet && associationInfo.IsSameAssociation(candidate.GetAssociation()) && cidsByEntity.ContainsKey(candidate.GetIdentifier().GetEntity()));
		foreach (Pair<IEntity, Identity> sourceEntity2 in sourceEntities)
		{
			cidsByEntity[sourceEntity2.First] = new CompositeIdentifier(tds, sourceEntity2.First, parameters, args, method, association);
		}
		return cidsByEntity;
	}

	public IDictionary<IAssociation, IDictionary<IEntity, CompositeIdentifier>> GetForeignCompositeIdentifiers(AssociationEntityInstancesDictionary entityInstancesByAssociation)
	{
		Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] tds = BuildCandidateIdentifierTypeDescriptors((ITypeDescriptor candidate) => candidate.IsAssociationSet && entityInstancesByAssociation.ContainsKey(candidate.GetAssociation()) && candidate.IsIdentifierSet);
		IDictionary<IAssociation, IDictionary<IEntity, CompositeIdentifier>> dictionary = new Dictionary<IAssociation, IDictionary<IEntity, CompositeIdentifier>>();
		foreach (KeyValuePair<IAssociation, Microsoft.BusinessData.Runtime.EntityInstanceCollection> item in entityInstancesByAssociation)
		{
			dictionary[item.Key] = new Dictionary<IEntity, CompositeIdentifier>();
			foreach (IEntityInstance item2 in item.Value)
			{
				dictionary[item.Key][item2.Entity] = new CompositeIdentifier(tds, item2.Entity, parameters, args, method, item.Key);
			}
		}
		return dictionary;
	}

	private Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] BuildCandidateIdentifierTypeDescriptors(Microsoft.SharePoint.BusinessData.MetadataModel.Filter candidateFilterDelegate)
	{
		Pair<ITypeDescriptor, IList<ITypeDescriptor>>[] array = new Pair<ITypeDescriptor, IList<ITypeDescriptor>>[args.Length];
		foreach (IParameter parameter in parameters)
		{
			ITypeDescriptor rootTypeDescriptor = parameter.GetRootTypeDescriptor();
			ref Pair<ITypeDescriptor, IList<ITypeDescriptor>> reference = ref array[parameter.OrdinalNumber];
			reference = new Pair<ITypeDescriptor, IList<ITypeDescriptor>>(rootTypeDescriptor, new List<ITypeDescriptor>(3));
			if (!rootTypeDescriptor.ContainsIdentifier)
			{
				continue;
			}
			ITypeDescriptorInternal typeDescriptorInternal = rootTypeDescriptor as ITypeDescriptorInternal;
			ITypeDescriptorCollection typeDescriptorsRecursive = typeDescriptorInternal.GetTypeDescriptorsRecursive(candidateFilterDelegate);
			foreach (ITypeDescriptor item in typeDescriptorsRecursive)
			{
				array[parameter.OrdinalNumber].Second.Add(item);
			}
		}
		return array;
	}
}
