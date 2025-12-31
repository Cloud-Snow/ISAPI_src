using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData;
using Microsoft.BusinessData.Infrastructure.Throttle;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.BusinessData.MetadataModel.Static;
using Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.BusinessData.SystemSpecific;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.MetadataModel;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class DatabaseBackedMetadataCatalog : IMetadataCatalog, IDisposable
{
	private Guid partitionId;

	private Guid serviceApplicationId;

	private MaterializerFactory materializerFactory;

	private BdcServiceApplicationProxy bdcServiceApplicationProxy;

	private LoadController loadController;

	private bool disposed;

	public IRuntimeHelper Helper => RuntimeHelper.Instance;

	public IExecutionContext CurrentExecutionContext => ExecutionContext.Current;

	internal MaterializerFactory MaterializerFactory => materializerFactory;

	internal BdcServiceApplicationProxy ServiceApplicationProxy => bdcServiceApplicationProxy;

	internal Guid ServiceApplicationId => serviceApplicationId;

	internal Guid PartitionId => partitionId;

	internal DatabaseBackedMetadataCatalog(Guid partitionId, BdcServiceApplicationProxy bdcServiceApplicationProxy)
	{
		materializerFactory = new MaterializerFactory(partitionId, this);
		this.bdcServiceApplicationProxy = bdcServiceApplicationProxy;
		this.partitionId = partitionId;
		loadController = bdcServiceApplicationProxy.GetLoadController();
	}

	~DatabaseBackedMetadataCatalog()
	{
		Dispose(disposing: false);
	}

	public INamedEntityDictionary GetEntities(string @namespace, string wildcardedName)
	{
		INamedEntityDictionary value = null;
		MaterializerFactory.CreateEntityMaterializer().GetNamespacedEntityDictionaryDictionary(@namespace, wildcardedName).TryGetValue(@namespace, out value);
		if (value == null)
		{
			value = new NamedEntityDictionary(0);
		}
		return value;
	}

	public INamespacedEntityDictionaryDictionary GetEntities(string wildcardedName)
	{
		return MaterializerFactory.CreateEntityMaterializer().GetNamespacedEntityDictionaryDictionary("*", wildcardedName);
	}

	public IEntity GetEntity(string @namespace, string name)
	{
		return MaterializerFactory.CreateEntityMaterializer().GetEntityByNameAndNamespace(@namespace, name);
	}

	public ILobSystem GetLobSystem(string name)
	{
		return MaterializerFactory.CreateLobSystemMaterializer().GetNamedLobSystemDictionary(Util.EscapeWildcards(name))[name];
	}

	public INamedLobSystemDictionary GetLobSystems(string wildcardedName)
	{
		return MaterializerFactory.CreateLobSystemMaterializer().GetNamedLobSystemDictionary(wildcardedName);
	}

	public IExecutionContext CreateExecutionContext()
	{
		return new ExecutionContext();
	}

	public ILoadController GetLoadController()
	{
		return loadController;
	}

	public IMetadataObject GetById(uint id, Type metadataObjectType)
	{
		if (metadataObjectType == null)
		{
			throw new ArgumentNullException("metadataObjectType");
		}
		if (metadataObjectType == typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.Entity) || metadataObjectType == typeof(IEntity))
		{
			return Microsoft.SharePoint.BusinessData.MetadataModel.Static.Entity.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.LobSystem) || metadataObjectType == typeof(ILobSystem))
		{
			return Microsoft.SharePoint.BusinessData.MetadataModel.Static.LobSystem.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.Action) || metadataObjectType == typeof(IAction))
		{
			return Microsoft.SharePoint.BusinessData.MetadataModel.Static.Action.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(ActionParameter) || metadataObjectType == typeof(IActionParameter))
		{
			return ActionParameter.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(Association) || metadataObjectType == typeof(IAssociation))
		{
			return Association.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(AssociationGroup) || metadataObjectType == typeof(IAssociationGroup))
		{
			return AssociationGroup.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(DataClass) || metadataObjectType == typeof(IDataClass))
		{
			return DataClass.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(Identifier) || metadataObjectType == typeof(IIdentifier))
		{
			return Identifier.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(FilterDescriptor) || metadataObjectType == typeof(IFilterDescriptor))
		{
			return FilterDescriptor.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(Method) || metadataObjectType == typeof(IMethod))
		{
			return Method.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(MethodInstance) || metadataObjectType == typeof(IMethodInstance))
		{
			return MethodInstance.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.LobSystemInstance) || metadataObjectType == typeof(ILobSystemInstance))
		{
			return Microsoft.SharePoint.BusinessData.MetadataModel.Static.LobSystemInstance.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(Parameter) || metadataObjectType == typeof(IParameter))
		{
			return Parameter.GetById(id, materializerFactory);
		}
		if (metadataObjectType == typeof(Microsoft.SharePoint.BusinessData.MetadataModel.Static.TypeDescriptor) || metadataObjectType == typeof(ITypeDescriptor))
		{
			return Microsoft.SharePoint.BusinessData.MetadataModel.Static.TypeDescriptor.GetById(id, materializerFactory);
		}
		throw new MetadataObjectNotFoundException(metadataObjectType, string.Format(CultureInfo.CurrentCulture, Resources.ResourceManager.GetString("ApplicationRegistry_Admin_MetadataObjectNotFoundById"), new object[1] { id }), ExceptionHelper.Instance);
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	private void Dispose(bool disposing)
	{
		if (!disposed && disposing && bdcServiceApplicationProxy != null)
		{
			bdcServiceApplicationProxy.Dispose();
		}
	}
}
