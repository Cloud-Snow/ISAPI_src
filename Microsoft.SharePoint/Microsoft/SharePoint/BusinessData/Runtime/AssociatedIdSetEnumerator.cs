using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;

namespace Microsoft.SharePoint.BusinessData.Runtime;

internal class AssociatedIdSetEnumerator : MarshalByRefObject, IAssociatedIdSetEnumerator, IEnumerator<IAssociatedIdSet>, IDisposable, IEnumerator
{
	private IAssociation association;

	private object returnStructure;

	private IEnumerator returnEnumerator;

	private ITypeDescriptor returnTD;

	private IAssociatedIdSet current;

	private bool isStreaming;

	private IDictionary<long, ITypeDescriptor> identifierTypeDescriptors;

	private IDictionary<long, ITypeDescriptor> typeDescriptorRoots;

	private IDictionary<long, ITypeDescriptor> typeDescriptorRootFirstChilds;

	private IDictionary<long, object> typeDescriptorCollections;

	private IDictionary<long, object[]> sourceIdentifiers;

	private object[] destinationIdentifiers;

	private bool? finishedState;

	private int knownSize;

	private int currentIndex;

	private bool disposed;

	public IAssociation Association
	{
		get
		{
			VerifyNotDisposed();
			return association;
		}
	}

	public IAssociatedIdSet Current
	{
		get
		{
			VerifyNotDisposed();
			if (finishedState != false)
			{
				throw new InvalidOperationException();
			}
			if (current == null)
			{
				foreach (ITypeDescriptor value in identifierTypeDescriptors.Values)
				{
					ITypeDescriptor typeDescriptor2 = typeDescriptorRoots[value.Id];
					ITypeDescriptor typeDescriptor3 = typeDescriptorRootFirstChilds[typeDescriptor2.Id];
					object instance = typeDescriptorCollections[typeDescriptor3.Id];
					ITypeReflector typeReflector = value.GetParameter().TypeReflector;
					object obj = typeReflector.Get(value, typeDescriptor3, instance);
					IIdentifier identifier = value.GetIdentifier();
					if (value.IsAssociationSet)
					{
						sourceIdentifiers[identifier.GetEntity().Id][identifier.OrdinalNumber] = obj;
					}
					else
					{
						destinationIdentifiers[identifier.OrdinalNumber] = obj;
					}
				}
				AssociatedIdSet associatedIdSet = new AssociatedIdSet(sourceIdentifiers.Count);
				associatedIdSet.SetDestinationIdentity(new Identity(destinationIdentifiers));
				foreach (IEntity source in association.GetSources())
				{
					associatedIdSet.SetSourceIdentity(source, new Identity(sourceIdentifiers[source.Id]));
				}
				current = associatedIdSet;
			}
			return current;
		}
	}

	object IEnumerator.Current
	{
		get
		{
			VerifyNotDisposed();
			return Current;
		}
	}

	internal AssociatedIdSetEnumerator(IAssociation association, object returnStructure, ITypeDescriptor returnTypeDescriptor)
	{
		this.association = association;
		this.returnStructure = returnStructure;
		returnTD = returnTypeDescriptor;
		identifierTypeDescriptors = new Dictionary<long, ITypeDescriptor>();
		typeDescriptorRoots = new Dictionary<long, ITypeDescriptor>();
		typeDescriptorRootFirstChilds = new Dictionary<long, ITypeDescriptor>();
		typeDescriptorCollections = new Dictionary<long, object>();
		finishedState = null;
		knownSize = -1;
		currentIndex = -1;
		destinationIdentifiers = new object[association.GetDestination().GetIdentifierCount()];
		sourceIdentifiers = new Dictionary<long, object[]>();
		foreach (IEntity source in association.GetSources())
		{
			object[] value = new object[source.GetIdentifierCount()];
			sourceIdentifiers.Add(source.Id, value);
		}
		Initialize();
	}

	private void Initialize()
	{
		ITypeDescriptorCollection typeDescriptorsWithIdentifiers = TypeDescriptorRuntime.Instance.GetTypeDescriptorsWithIdentifiers(returnTD);
		foreach (ITypeDescriptor item in typeDescriptorsWithIdentifiers)
		{
			IIdentifier identifier = item.GetIdentifier();
			if ((item.IsAssociationSet && (item.GetAssociation() == association || (item.GetAssociation().AssociationGroup == association.AssociationGroup && association.AssociationGroup != null))) || (!item.IsAssociationSet && identifier.GetEntity().Id == association.GetDestination().Id))
			{
				identifierTypeDescriptors.Add(identifier.Id, item);
			}
		}
		int num = association.GetDestination().GetIdentifierCount();
		foreach (IEntity source in association.GetSources())
		{
			num += source.GetIdentifierCount();
		}
		if (identifierTypeDescriptors.Count != num)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_AssociatedIdEnumerator_ResultIncorrectIdentifiers"), new object[3]
			{
				association.Name,
				association.GetMethod().GetDataClass().Name,
				association.GetMethod().GetDataClass().Namespace
			}));
		}
		foreach (ITypeDescriptor value in identifierTypeDescriptors.Values)
		{
			ITypeDescriptor typeDescriptor3 = FindAndValidateCollectionFirstChild(value);
			ITypeDescriptor parentTypeDescriptor = typeDescriptor3.GetParentTypeDescriptor();
			typeDescriptorRoots.Add(value.Id, parentTypeDescriptor);
			typeDescriptorRootFirstChilds[parentTypeDescriptor.Id] = typeDescriptor3;
		}
		if (returnStructure == null)
		{
			isStreaming = false;
			knownSize = 0;
			return;
		}
		if (returnTD.IsCollection)
		{
			returnEnumerator = returnStructure as IEnumerator;
			isStreaming = true;
			return;
		}
		isStreaming = false;
		ITypeReflector typeReflector = returnTD.GetParameter().TypeReflector;
		foreach (ITypeDescriptor value2 in typeDescriptorRoots.Values)
		{
			object obj = typeReflector.Get(value2, returnTD, returnStructure);
			int collectionSize = typeReflector.GetCollectionSize(value2, obj);
			if (knownSize == -1)
			{
				knownSize = collectionSize;
			}
			else if (knownSize != collectionSize)
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_AssociatedIdEnumerator_ResultArraySizeMismatch"), new object[3]
				{
					association.Name,
					association.GetMethod().GetDataClass().Name,
					association.GetMethod().GetDataClass().Namespace
				}));
			}
			typeDescriptorCollections[value2.Id] = obj;
		}
	}

	private ITypeDescriptor FindAndValidateCollectionFirstChild(ITypeDescriptor leaf)
	{
		ITypeDescriptor typeDescriptor = leaf;
		ITypeDescriptor typeDescriptor2 = typeDescriptor.GetParentTypeDescriptor();
		ITypeDescriptor typeDescriptor3 = null;
		while (typeDescriptor != returnTD)
		{
			if (typeDescriptor2.IsCollection)
			{
				if (typeDescriptor3 != null)
				{
					throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_AssociatedIdEnumerator_ResultTooComplex"), new object[3]
					{
						association.Name,
						association.GetMethod().GetDataClass().Name,
						association.GetMethod().GetDataClass().Namespace
					}));
				}
				typeDescriptor3 = typeDescriptor;
			}
			typeDescriptor = typeDescriptor2;
			typeDescriptor2 = ((!typeDescriptor.IsRoot()) ? typeDescriptor.GetParentTypeDescriptor() : null);
		}
		if (typeDescriptor3 == null)
		{
			throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_AssociatedIdEnumerator_ResultNoCollection"), new object[3]
			{
				association.Name,
				association.GetMethod().GetDataClass().Name,
				association.GetMethod().GetDataClass().Namespace
			}));
		}
		return typeDescriptor3;
	}

	public void Dispose()
	{
		if (returnEnumerator != null)
		{
			if (returnEnumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
			returnEnumerator = null;
		}
		if (returnStructure != null)
		{
			if (returnStructure is IDisposable disposable2)
			{
				disposable2.Dispose();
			}
			returnStructure = null;
		}
		association = null;
		current = null;
		destinationIdentifiers = null;
		identifierTypeDescriptors = null;
		returnTD = null;
		sourceIdentifiers = null;
		typeDescriptorCollections = null;
		typeDescriptorRootFirstChilds = null;
		typeDescriptorRoots = null;
		disposed = true;
	}

	private void VerifyNotDisposed()
	{
		if (disposed)
		{
			throw new ObjectDisposedException(Resources.ResourceManager.GetString("ApplicationRegistry_BulkMethods_AssociatedIdEnumerator_ResultDisposed"));
		}
	}

	public bool MoveNext()
	{
		VerifyNotDisposed();
		current = null;
		bool flag;
		if (isStreaming)
		{
			flag = returnEnumerator.MoveNext();
			if (flag)
			{
				typeDescriptorCollections[typeDescriptorRootFirstChilds[returnTD.Id].Id] = returnEnumerator.Current;
			}
		}
		else
		{
			flag = ++currentIndex < knownSize;
			if (flag)
			{
				ITypeReflector typeReflector = returnTD.GetParameter().TypeReflector;
				foreach (ITypeDescriptor value2 in typeDescriptorRoots.Values)
				{
					object instance = typeDescriptorCollections[value2.Id];
					ITypeDescriptor typeDescriptor2 = typeDescriptorRootFirstChilds[value2.Id];
					object value = typeReflector.Get(typeDescriptor2, value2, instance, currentIndex);
					typeDescriptorCollections[typeDescriptor2.Id] = value;
				}
			}
		}
		finishedState = !flag;
		return flag;
	}

	public void Reset()
	{
		throw new NotSupportedException();
	}
}
