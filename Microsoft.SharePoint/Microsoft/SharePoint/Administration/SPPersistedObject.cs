using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Management.Automation;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Permissions;
using System.Text;
using System.Threading;
using System.Web;
using System.Xml;
using System.Xml.Linq;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

/// <summary>Provides the methods for an object to automatically serialize its state, persist that state in a permanent store, retrieve it at a later time, and deserialize it back into an in-memory object.</summary>
[Guid("3B60B328-F4D6-4902-BEC6-E904179FA246")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType(ForcePolymorphicForReturnTypes = true)]
public class SPPersistedObject : SPAutoSerializingObject, ICloneable
{
	public delegate void CodeToRunWithRetries();

	private long m_Version = SPConstants.InvalidRowVersion;

	private bool m_WasDeleted;

	private Guid m_Id = Guid.Empty;

	private bool m_WasIdUserSet;

	private SPObjectStatus m_Status;

	private string m_Name;

	internal Guid m_ParentId = Guid.Empty;

	private string m_ToString;

	private bool m_EnsureOnUpdate;

	private bool m_InCoreUpdate;

	internal bool m_SkipCanaryValidation;

	private bool m_SkipPersistedStoreWriteCheck;

	internal bool m_SkipObjectCallbackCheck;

	private ISPPersistedStoreProvider m_PersistedStoreProvider;

	[Persisted]
	private bool m_DeploymentLocked;

	[Persisted]
	internal Hashtable m_UpgradedPersistedFields = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));

	[Persisted]
	private Hashtable m_Properties;

	internal List<Guid> m_Dependencies;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private string m_LastUpdatedUser;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private string m_LastUpdatedProcess;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private string m_LastUpdatedMachine;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private DateTime m_LastUpdatedTime;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private string m_LastUpdatedStackTrace;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private int m_LastUpdatedThreadId;

	[Persisted(PersistedAttributeMergeType.NonMerge)]
	private Guid m_LastUpdatedCorrelationId = Guid.Empty;

	/// <summary>Gets or sets the name that identifies a particular instance of the object.</summary>
	/// <returns>A string that contains the name of the object.</returns>
	public string Name
	{
		get
		{
			return m_Name;
		}
		set
		{
			if (PersistedStoreProvider != null && !PersistedStoreProvider.DoesCurrentUserHaveWritePermission(this))
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			if (value == null)
			{
				throw new ArgumentNullException("value");
			}
			m_Name = value.Trim();
		}
	}

	/// <summary>Gets the display name that describes the object type in the administrative user interface. </summary>
	/// <returns>A string that contains the name of the object type.</returns>
	public virtual string TypeName => GetType().ToString();

	/// <summary>Gets the display name that describes the persisted object instance within the administrative user interface.</summary>
	/// <returns>A string that contains the name.</returns>
	public virtual string DisplayName => Name;

	/// <summary>Gets or sets the GUID that is associated with the object. </summary>
	/// <returns> A System.Guid object that identifies the object.</returns>
	public Guid Id
	{
		get
		{
			return m_Id;
		}
		set
		{
			if (PersistedStoreProvider != null && !PersistedStoreProvider.DoesCurrentUserHaveWritePermission(this))
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			if (DependencyIds != null && DependencyIds.Count != 0)
			{
				StringBuilder stringBuilder = new StringBuilder();
				foreach (Guid dependencyId in DependencyIds)
				{
					stringBuilder.AppendLine();
					stringBuilder.Append(dependencyId);
				}
				throw new InvalidOperationException(SPResource.GetString("CannotChangeDependencyParentObjectId", m_Id, stringBuilder.ToString()));
			}
			m_Id = value;
			m_WasIdUserSet = true;
		}
	}

	internal bool WasIdUserSet => m_WasIdUserSet;

	/// <summary>Gets or sets the status of the object that the class represents.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPObjectStatus" /> value that specifies the object status. In the context of an <see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" /> object, the Online and Disabled values correspond respectively to the Ready and Offline values that can be selected through the Database status box on the Manage Content Database Settings page in SharePoint Central Administration.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPObjectStatus Status
	{
		get
		{
			return m_Status;
		}
		set
		{
			if (PersistedStoreProvider != null && !PersistedStoreProvider.DoesCurrentUserHaveWritePermission(this))
			{
				throw new SecurityException(SPResource.GetString("AccessDenied"));
			}
			m_Status = value;
		}
	}

	/// <summary>Gets the ID of the parent class that declares the object.</summary>
	/// <returns>A string that contains the ID of the parent class in a format like the following: SPWebService Parent=SPFarm Name=SharePoint_Config_4b7db004-6454-4412-aebf-2f97ab432ee1</returns>
	public SPPersistedObject Parent
	{
		get
		{
			if (PersistedStoreProvider == null)
			{
				return null;
			}
			return PersistedStoreProvider.GetParent(this);
		}
	}

	/// <summary>Gets the time that the object was last updated.</summary>
	/// <returns>A 64-bit integer that indicates the time the object was last updated. </returns>
	public long Version => m_Version;

	public bool DeploymentLocked
	{
		get
		{
			return m_DeploymentLocked;
		}
		set
		{
			ULS.SendTraceTag(4469763u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Setting DeploymentLockState to {0} for {1}", value, this);
			m_DeploymentLocked = value;
		}
	}

	/// <summary>Gets a property bag that is used to store properties for the persisted object.</summary>
	/// <returns>A System.Collections.HashTable object that consists of key-and-value pairs that contain custom property settings.</returns>
	public Hashtable Properties
	{
		get
		{
			Hashtable hashtable = m_Properties;
			if (hashtable == null)
			{
				hashtable = (m_Properties = new Hashtable(StringComparer.InvariantCultureIgnoreCase));
			}
			return hashtable;
		}
	}

	internal Guid ParentId
	{
		get
		{
			return m_ParentId;
		}
		set
		{
			m_ParentId = value;
		}
	}

	protected internal bool WasCreated => m_Version != SPConstants.InvalidRowVersion;

	internal bool WasDeleted => m_WasDeleted;

	internal bool InCoreUpdate => m_InCoreUpdate;

	internal List<Guid> DependencyIds => m_Dependencies;

	internal SPConfigurationDatabase ConfigurationDatabase
	{
		get
		{
			if (PersistedStoreProvider == null)
			{
				ULS.SendTraceTag(8226464u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "PersistedStoreProvider is null");
			}
			if (PersistedStoreProvider != null)
			{
				return PersistedStoreProvider.ConfigurationDatabase;
			}
			return null;
		}
	}

	internal ISPPersistedStoreProvider PersistedStoreProvider
	{
		get
		{
			return m_PersistedStoreProvider;
		}
		set
		{
			if (value == null)
			{
				ULS.SendTraceTag(8226465u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium, "m_PersistedStoreProvider is being set to null. Call stack: {0}", Environment.StackTrace);
			}
			m_PersistedStoreProvider = value;
		}
	}

	/// <summary>Gets the server farm where the object lives.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPFarm" /> object that represents the server farm.</returns>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public SPFarm Farm
	{
		get
		{
			if (GetType() == typeof(SPFarm))
			{
				return (SPFarm)this;
			}
			if (PersistedStoreProvider != null)
			{
				return PersistedStoreProvider.Farm;
			}
			return null;
		}
	}

	internal LastUpdateInfo LastUpdateInfo
	{
		get
		{
			return new LastUpdateInfo
			{
				User = m_LastUpdatedUser,
				Process = m_LastUpdatedProcess,
				Machine = m_LastUpdatedMachine,
				Time = m_LastUpdatedTime,
				ThreadId = m_LastUpdatedThreadId,
				StackTrace = m_LastUpdatedStackTrace,
				CorrelationId = m_LastUpdatedCorrelationId
			};
		}
		set
		{
			m_LastUpdatedUser = value.User;
			m_LastUpdatedProcess = value.Process;
			m_LastUpdatedMachine = value.Machine;
			m_LastUpdatedTime = value.Time;
			m_LastUpdatedThreadId = value.ThreadId;
			m_LastUpdatedStackTrace = value.StackTrace;
			m_LastUpdatedCorrelationId = value.CorrelationId;
		}
	}

	internal void RenameWithoutValidation(string value)
	{
		if (value == null)
		{
			throw new ArgumentNullException("value");
		}
		m_Name = value.Trim();
		try
		{
			m_SkipPersistedStoreWriteCheck = true;
			Update();
		}
		finally
		{
			m_SkipPersistedStoreWriteCheck = false;
		}
	}

	internal void InvalidateRowVersion()
	{
		m_Version = SPConstants.InvalidRowVersion;
	}

	internal void SetVersion(long version)
	{
		m_Version = version;
	}

	/// <summary>Reserved for internal use only. </summary>
	public SPPersistedObject()
	{
	}

	/// <summary>Returns a Boolean value that indicates whether the two specified persisted objects are equal.</summary>
	/// <returns>true if the two persisted objects are equal; otherwise, false.</returns>
	/// <param name="a">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the first object to be compared.</param>
	/// <param name="b">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the second object to be compared.</param>
	public static bool operator ==(SPPersistedObject a, SPPersistedObject b)
	{
		if (!object.ReferenceEquals(a, b))
		{
			if ((object)a != null && (object)b != null)
			{
				return a.Id == b.Id;
			}
			return false;
		}
		return true;
	}

	/// <summary>Returns a Boolean value that indicates whether the two specified persisted objects are not equal.</summary>
	/// <returns>true if the two persisted objects are not equal; otherwise, false.</returns>
	/// <param name="a">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the first object to be compared.</param>
	/// <param name="b">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the second object to be compared.</param>
	public static bool operator !=(SPPersistedObject a, SPPersistedObject b)
	{
		return !(a == b);
	}

	/// <summary>Determines whether the current persisted object equals the specified object.</summary>
	/// <returns>true if the specified objects are equal; otherwise, false.</returns>
	/// <param name="obj">An object that represents the object with which to compare the current persisted object.</param>
	public override bool Equals(object obj)
	{
		return this == obj as SPPersistedObject;
	}

	/// <summary>Serves as a hash function for the persisted object.</summary>
	/// <returns>A hash code for the current persisted object.</returns>
	public override int GetHashCode()
	{
		return Id.GetHashCode();
	}

	/// <summary>Causes the object to save its state and propagate changes to all the computers in the server farm.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual void Update()
	{
		BaseUpdate();
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected virtual bool HasAdditionalUpdateAccess()
	{
		return false;
	}

	public void LegacyUpdate()
	{
		ULS.SendTraceTag(4469764u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "Bypassing deployment-time only update lock.  Performing legacy update of the high-level SPPersistedObject {0}.  System performance may be impacted by a configuration cache refresh.  Stack: {1}", this, SPUtility.StackTraceString(ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Medium));
		BaseUpdateCore(legacyUpdate: true);
	}

	internal void BaseUpdate()
	{
		BaseUpdateCore(legacyUpdate: false);
	}

	private void BaseUpdateCore(bool legacyUpdate)
	{
		ULS.SendTraceTag(947417466u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "Updating SPPersistedObject {0}. Version: {1} Ensure: {2}, SkipObjectCallbackCheck: {3}, HashCode: {4}, Id: {5}, Stack: {6}", ToString(), m_Version, m_EnsureOnUpdate, m_SkipObjectCallbackCheck, base.GetHashCode(), Id.ToString(), SPUtility.StackTraceString(ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium));
		ValidateUpdatePermission(legacyUpdate);
		m_InCoreUpdate = true;
		SPPersistedObjectChangeEvent changeType = SPPersistedObjectChangeEvent.Change;
		bool wasCreated = WasCreated;
		if (!WasCreated)
		{
			ULS.SendTraceTag(946108791u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Creating the SPPersistedObject. Updating object for the first time. {0}", this);
			changeType = SPPersistedObjectChangeEvent.Create;
			OnPreCreate();
			if (m_SkipObjectCallbackCheck)
			{
				SPPersistedUpgradableObject sPPersistedUpgradableObject = this as SPPersistedUpgradableObject;
				if (sPPersistedUpgradableObject != null)
				{
					sPPersistedUpgradableObject.InvalidateCompatibility();
				}
			}
			else if (this is IUpgradable { NeedsUpgrade: false } upgradable)
			{
				upgradable.NeedsUpgrade = false;
			}
		}
		long version = PersistedStoreProvider.PutObject(this, m_EnsureOnUpdate);
		m_Version = version;
		PersistedStoreProvider.InvalidateCollectionCache(Id, GetType(), changeType);
		if (!wasCreated)
		{
			OnPostCreate();
		}
		m_EnsureOnUpdate = false;
		m_InCoreUpdate = false;
		ULS.SendTraceTag(943219560u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "{0}", string.Format(CultureInfo.InvariantCulture, "Exiting SPPersistedObject.Update() for {0}", new object[1] { ToString() }));
	}

	private void ValidateUpdatePermission(bool legacyUpdate)
	{
		if (!legacyUpdate && WasCreated && DeploymentLocked)
		{
			throw new InvalidOperationException(SPResource.GetString("PostSetupConfigUpdatesDisallowed", this));
		}
		if (!m_SkipPersistedStoreWriteCheck && !PersistedStoreProvider.DoesCurrentUserHaveWritePermission(this) && !HasAdditionalUpdateAccess())
		{
			ULS.SendTraceTag(946108789u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "The SPPersistedObject, {0}, could not be updated because the current user is not a Farm Administrator.", ToString());
			PersistedStoreProvider.InvalidateCache(this);
			throw new SecurityException(SPResource.GetString("AccessDenied"));
		}
		if (m_SkipCanaryValidation)
		{
			m_SkipCanaryValidation = false;
		}
		else if (HttpContext.Current != null && HttpContext.Current.Items["FormDigestValidated"] == null)
		{
			ULS.SendTraceTag(943219558u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Verbose, "{0}", "Validating canary.");
			if (!SPUtility.ValidateFormDigest())
			{
				PersistedStoreProvider.InvalidateCache(this);
				throw new SecurityException();
			}
		}
		try
		{
			Validate();
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946108790u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.High, "The SPPersistedObject, {0}, could not be updated because validation failed. {1}", ToString(), ex.Message);
			PersistedStoreProvider.InvalidateCache(this);
			throw;
		}
	}

	/// <summary>Removes the object from the collection and the server farm.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual void Delete()
	{
		ULS.SendTraceTag(946108792u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "Deleting the SPPersistedObject, {0}.", ToString());
		PersistedStoreProvider.DeleteObject(this);
		m_WasDeleted = true;
		PersistedStoreProvider.InvalidateCollectionCache(Id, GetType(), SPPersistedObjectChangeEvent.Delete);
		ULS.SendTraceTag(943219562u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Verbose, "{0}", string.Format(CultureInfo.InvariantCulture, "Exiting SPPersistedObject.Delete() for {0}", new object[1] { ToString() }));
	}

	/// <summary>Makes the necessary changes to the local server to use the object.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual void Provision()
	{
	}

	/// <summary>Makes the necessary changes to the local server to clean up after deleting the object.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual void Unprovision()
	{
	}

	/// <summary>Returns the type and name of an object and of all its ancestors (parent, grandparent, and so on).</summary>
	/// <returns>A string that contains the type and name of the object.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		if (m_ToString == null)
		{
			m_ToString = CreateDiagnosticString();
		}
		return m_ToString;
	}

	internal string CreateDiagnosticString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(GetType().Name);
		if (!string.IsNullOrEmpty(Name))
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, " Name={0}", new object[1] { Name });
		}
		return stringBuilder.ToString();
	}

	/// <summary>Frees the memory cache that is  used by the object.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public void Uncache()
	{
		PersistedStoreProvider.InvalidateCache(this);
	}

	/// <summary>Returns a clone of the object that does not come from the in-memory cache, which enables calling code to help ensure thread safety.</summary>
	/// <returns>An object that provides a copy of the current persisted object.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public object Clone()
	{
		return PersistedStoreProvider.CloneObject(this);
	}

	/// <summary>Returns the child object of the persisted object based on the specified name.</summary>
	/// <returns>A type that represents the child of the persisted object.</returns>
	/// <param name="name">A string that contains the name of the child object.</param>
	/// <typeparam name="T"></typeparam>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.GenericMethod)]
	public T GetChild<T>(string name) where T : SPPersistedObject, new()
	{
		return (T)PersistedStoreProvider.GetObject(name, Id, typeof(T));
	}

	/// <summary>Returns the child of the persisted object based on the specified type.</summary>
	/// <returns>A type that represents the child of the persisted object.</returns>
	/// <typeparam name="T"></typeparam>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.GenericMethod)]
	public T GetChild<T>() where T : SPPersistedObject, new()
	{
		return GetChild<T>(string.Empty);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public void RunWithConcurrencyRetries(CodeToRunWithRetries codeToRunWithConcurrencyRetries)
	{
		RunWithConcurrencyRetries(5, codeToRunWithConcurrencyRetries);
	}

	/// <summary>Initializes a new instance of a <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> class based on the specified name and parent object when creating a persisted object.</summary>
	/// <param name="name">A string that contains the name for the new persisted object.</param>
	/// <param name="parent">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the parent object.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedConstructor)]
	protected SPPersistedObject(string name, SPPersistedObject parent)
		: this(name, parent, Guid.NewGuid())
	{
	}

	/// <summary>Initializes a new instance of a <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> class based on the specified name, parent object, and GUID when creating a persisted object.</summary>
	/// <param name="name">A string that contains the name for the persisted object.</param>
	/// <param name="parent">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the parent object.</param>
	/// <param name="id">A System.Guid object that identifies the persisted object.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedConstructor)]
	protected SPPersistedObject(string name, SPPersistedObject parent, Guid id)
	{
		InitializeCore(parent.PersistedStoreProvider, id, parent.Id, name);
	}

	internal SPPersistedObject(ISPPersistedStoreProvider persistedStoreProvider)
	{
		if (persistedStoreProvider == null)
		{
			persistedStoreProvider = this as ISPPersistedStoreProvider;
		}
		Guid guid = Guid.NewGuid();
		string name = persistedStoreProvider.Name;
		InitializeCore(persistedStoreProvider, guid, guid, name);
	}

	/// <summary>Validates the state of all fields before persisting the object. </summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected virtual void Validate()
	{
		if (m_WasDeleted)
		{
			throw new InvalidOperationException(SPResource.GetString("UpdatingDeletedObject"));
		}
	}

	private void RunWithConcurrencyRetries(int maxAttempts, CodeToRunWithRetries codeToRunWithRetries)
	{
		RunWithRetries<SPConcurrencyException>(maxAttempts, codeToRunWithRetries);
	}

	private void RunWithRetries<T>(int maxAttempts, CodeToRunWithRetries codeToRunWithRetries)
	{
		if (maxAttempts < 2)
		{
			throw new ArgumentOutOfRangeException("maxAttempts");
		}
		int num = 1;
		while (true)
		{
			try
			{
				codeToRunWithRetries();
				break;
			}
			catch (RuntimeException ex)
			{
				if (ex.InnerException is T && num++ < maxAttempts)
				{
					Uncache();
					SPPersistedObject clone = Farm.GetObject(Id);
					Initialize(clone);
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
			catch (Exception ex2)
			{
				if (ex2 is T && num++ < maxAttempts)
				{
					Uncache();
					SPPersistedObject clone2 = Farm.GetObject(Id);
					Initialize(clone2);
					Thread.Sleep(5000);
					continue;
				}
				throw;
			}
		}
	}

	/// <summary>Causes the object to save its state and propagate changes to all the computers in the server farm based on a Boolean value that specifies whether to raise an exception if the object already exists.</summary>
	/// <param name="ensure">If true, the method does not raise an exception if the object exists and reinitializes the object with the existing object's data; otherwise, false.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual void Update(bool ensure)
	{
		m_EnsureOnUpdate = ensure;
		Update();
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public virtual void UpdateWithNoObjectCallbackCheck()
	{
		m_SkipObjectCallbackCheck = true;
		try
		{
			Update();
		}
		finally
		{
			m_SkipObjectCallbackCheck = false;
		}
	}

	internal static SPAutoSerializingObject GetInstance(XmlNode xml, Guid classId, bool bResolveMissingTypes)
	{
		if (xml == null)
		{
			throw new ArgumentNullException("xml");
		}
		XmlAttribute xmlAttribute = xml.Attributes[SPConstants.SerializedFieldType];
		if (xmlAttribute == null)
		{
			throw new ArgumentNullException("attr");
		}
		string value = xmlAttribute.Value;
		Type type = SPTypeSerializer.DeserializeType(value, classId, bResolveMissingTypes);
		if (type != null)
		{
			return SPAutoSerializingObject.GetInstanceFromType(type, value);
		}
		return null;
	}

	internal static SPAutoSerializingObject GetInstance(XElement xml, Guid classId, bool bResolveMissingTypes)
	{
		if (xml == null)
		{
			throw new ArgumentNullException("xml");
		}
		XAttribute xAttribute = xml.Attribute(SPConstants.SerializedFieldType);
		if (xAttribute == null)
		{
			throw new ArgumentNullException("attr");
		}
		string value = xAttribute.Value;
		Type type = SPTypeSerializer.DeserializeType(value, classId, bResolveMissingTypes);
		if (type != null)
		{
			return SPAutoSerializingObject.GetInstanceFromType(type, value);
		}
		return null;
	}

	internal void Initialize(SPPersistedObject clone)
	{
		Initialize(clone.PersistedStoreProvider, clone.Id, clone.ParentId, clone.Name, clone.Status, clone.Version, clone.GetStateXml());
	}

	internal static SPPersistedObject CreateFromFile(FileInfo fi, SPPersistedObject parent)
	{
		SPPersistedObject sPPersistedObject = null;
		try
		{
			using (Microsoft.SharePoint.Utilities.SecurityContext.RevertToSelf())
			{
				if (!fi.Exists)
				{
					return null;
				}
				using FileStream fileStream = SPServer.OpenFile(fi, forWriting: false);
				if (fileStream == null)
				{
					return null;
				}
				using XmlTextReader xmlTextReader = new XmlTextReader(fileStream);
				xmlTextReader.DtdProcessing = DtdProcessing.Prohibit;
				xmlTextReader.MoveToContent();
				Guid id = Guid.NewGuid();
				Guid id2 = parent.Id;
				Guid classId = new Guid(xmlTextReader.GetAttribute("classId"));
				string name = XmlConvert.DecodeName(xmlTextReader.GetAttribute("name"));
				SPObjectStatus status = (SPObjectStatus)int.Parse(xmlTextReader.GetAttribute("status"), NumberFormatInfo.InvariantInfo);
				XmlDocument xmlDocument = new XmlDocument();
				xmlTextReader.Read();
				xmlDocument.Load(xmlTextReader);
				sPPersistedObject = (SPPersistedObject)GetInstance(xmlDocument.DocumentElement, classId, parent.ConfigurationDatabase.AutoResolveMissingTypes);
				if (sPPersistedObject != null)
				{
					sPPersistedObject.Initialize(parent.ConfigurationDatabase, id, id2, name, status, SPConstants.InvalidRowVersion, xmlDocument);
				}
			}
		}
		catch (UnauthorizedAccessException ex)
		{
			ULS.SendTraceTag(4286153u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, ex.ToString());
			sPPersistedObject = null;
		}
		catch (XmlException ex2)
		{
			ULS.SendTraceTag(4286154u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, ex2.ToString());
			sPPersistedObject = null;
		}
		catch (FileNotFoundException ex3)
		{
			ULS.SendTraceTag(4286155u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, ex3.ToString());
			sPPersistedObject = null;
		}
		catch (DirectoryNotFoundException ex4)
		{
			ULS.SendTraceTag(4286156u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, ex4.ToString());
			sPPersistedObject = null;
		}
		catch (Exception ex5)
		{
			ULS.SendTraceTag(4286157u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, ex5.ToString());
			sPPersistedObject = null;
			throw;
		}
		return sPPersistedObject;
	}

	private static Guid GetImportParentId(string scope, SPConfigurationDatabase configDb)
	{
		switch (scope)
		{
		case "Farm":
			return configDb.Farm.Id;
		case "WebService":
			return SPWebService.ContentService.Id;
		case "WebApplication":
		{
			using (IEnumerator<SPWebApplication> enumerator = SPWebService.ContentService.WebApplications.GetEnumerator())
			{
				if (enumerator.MoveNext())
				{
					SPWebApplication current = enumerator.Current;
					return current.Id;
				}
			}
			throw new InvalidOperationException("Web Application scoped features cannot be imported.  No web applications have been created.");
		}
		default:
			throw new InvalidOperationException("Unsupported SPPersistedObject Import Scope: " + scope);
		}
	}

	internal void Initialize(ISPPersistedStoreProvider persistedStoreProvider, Guid id, Guid parentId, string name, SPObjectStatus status, long version, XmlDocument state)
	{
		try
		{
			InitializeCore(persistedStoreProvider, id, parentId, name);
			m_Status = status;
			m_Version = version;
			m_ContainingObject = this;
			SPConfigurationDatabase sPConfigurationDatabase = persistedStoreProvider as SPConfigurationDatabase;
			SetStateXml(state, sPConfigurationDatabase != null && sPConfigurationDatabase.AutoResolveMissingTypes);
			if (sPConfigurationDatabase != null)
			{
				sPConfigurationDatabase.InvalidateNameCache(this);
			}
			try
			{
				OnDeserialization();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3249866u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "The SPPersistedObject with Name {0}, Id {1}, Parent {2} OnDeserialization method failed with the following error.  The method will be called again during the next cache refresh or process restart.:\n{3}", name, id, parentId, ex.ToString()));
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(926246010u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "The SPPersistedObject with Name {0}, Id {1}, Parent {2} failed to initialize with the following error:\n{3}", name, id, parentId, ex2.ToString()));
			throw;
		}
		TraceInitialize(persistedStoreProvider, id, parentId, name, status, version);
	}

	private void TraceInitialize(ISPPersistedStoreProvider persistedStoreProvider, Guid id, Guid parentId, string name, SPObjectStatus status, long version)
	{
		try
		{
			ULS.SendTraceTag(6848668u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.Medium, "{0}", string.Format(CultureInfo.InvariantCulture, "Refreshed SPPersistedObject with Name {0}, Id {1}, Parent {2}, Version {3}. Last update info: [{4}]", name, id, parentId, version, LastUpdateInfo));
			ULSTraceLevel level = ULSTraceLevel.Verbose;
			string text = SPUtility.StackTraceString(ULSCat.msoulscat_WSS_ConfigCache, level);
			if (!string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(6848669u, ULSCat.msoulscat_WSS_ConfigCache, level, "SPPersistedObject refresh stack trace: {0}", text);
			}
		}
		catch
		{
		}
	}

	internal void Initialize(ISPPersistedStoreProvider persistedStoreProvider, Guid id, Guid parentId, string name, SPObjectStatus status, long version, XElement state)
	{
		try
		{
			InitializeCore(persistedStoreProvider, id, parentId, name);
			m_Status = status;
			m_Version = version;
			m_ContainingObject = this;
			SPConfigurationDatabase sPConfigurationDatabase = persistedStoreProvider as SPConfigurationDatabase;
			SetStateXmlNew(state.Elements(), isMerge: false, sPConfigurationDatabase != null && sPConfigurationDatabase.AutoResolveMissingTypes);
			if (sPConfigurationDatabase != null)
			{
				sPConfigurationDatabase.InvalidateNameCache(this);
			}
			try
			{
				OnDeserialization();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(8128290u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "The SPPersistedObject with Name {0}, Id {1}, Parent {2} OnDeserialization method failed with the following error.  The method will be called again during the next cache refresh or process restart.:\n{3}", name, id, parentId, ex.ToString()));
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(8128291u, ULSCat.msoulscat_WSS_ConfigCache, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, "The SPPersistedObject with Name {0}, Id {1}, Parent {2} failed to initialize with the following error:\n{3}", name, id, parentId, ex2.ToString()));
			throw;
		}
		TraceInitialize(persistedStoreProvider, id, parentId, name, status, version);
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected virtual void OnPreCreate()
	{
	}

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected virtual void OnPostCreate()
	{
	}

	/// <summary>Called immediately after the base class deserializes itself to do additional work.</summary>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ProtectedMethod)]
	protected override void OnDeserialization()
	{
		if (m_Properties != null)
		{
			Hashtable properties = new Hashtable(m_Properties, StringComparer.InvariantCultureIgnoreCase);
			m_Properties = properties;
		}
		base.OnDeserialization();
	}

	private void InitializeCore(ISPPersistedStoreProvider persistedStoreProvider, Guid id, Guid parentId, string name)
	{
		m_PersistedStoreProvider = persistedStoreProvider;
		m_Id = id;
		m_ParentId = parentId;
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		m_Name = name.Trim();
	}
}
