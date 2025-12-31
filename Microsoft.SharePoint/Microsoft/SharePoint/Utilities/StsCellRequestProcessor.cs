using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Cobalt;
using Cobalt.AllMetrics;
using Cobalt.BinarySerialization;
using Cobalt.ComponentMonitoring;
using Cobalt.StreamObjects;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint.Utilities;

internal class StsCellRequestProcessor : RequestProcessor
{
	private class UpgradeTelemetry
	{
		[SerializationElement("SerializedUpgradeTelemetryBlob")]
		private class SerializedUpgradeTelemetryBlobElement : SerializationElementBaseX<SerializedUpgradeTelemetryBlobElement>
		{
			[SerializationAttribute(0)]
			public ulong LastUpgradeAttemptUtcTicks { get; set; }

			[SerializationAttribute(0)]
			public ulong LastFailedAttemptUtcTicks { get; set; }

			[SerializationAttribute(0)]
			public ulong CountOfFailedAttempts { get; set; }

			[SerializationAttribute(0)]
			public Atom PreUpgradeKnowledge { get; set; }

			[SerializationAttribute(0)]
			public Atom PostUpgradeKnowledge { get; set; }

			[SerializationAttribute(0)]
			public ulong NonRetryableError { get; set; }

			public override void BinaryWriteElementData(CobaltBinaryWriter writer)
			{
				SerializationHeaderFooters.WriteItemGroupId(writer, 0, SizeItemGroup());
				Primitives.WriteUInt(writer, LastUpgradeAttemptUtcTicks);
				Primitives.WriteUInt(writer, LastFailedAttemptUtcTicks);
				Primitives.WriteUInt(writer, CountOfFailedAttempts);
				Primitives.WriteAtom(writer, PreUpgradeKnowledge);
				Primitives.WriteAtom(writer, PostUpgradeKnowledge);
				Primitives.WriteUInt(writer, NonRetryableError);
			}

			private ulong SizeItemGroup()
			{
				ulong num = 0uL;
				num += Primitives.SerializedSizeOfUInt(LastUpgradeAttemptUtcTicks);
				num += Primitives.SerializedSizeOfUInt(LastFailedAttemptUtcTicks);
				num += Primitives.SerializedSizeOfUInt(CountOfFailedAttempts);
				num += Primitives.SerializedSizeOfAtom(PreUpgradeKnowledge);
				num += Primitives.SerializedSizeOfAtom(PostUpgradeKnowledge);
				return num + Primitives.SerializedSizeOfUInt(NonRetryableError);
			}

			protected override void ReadItemGroup(CobaltBinaryReader reader, int groupId, long positionEndOfAttributeGroup)
			{
				if (groupId != 0 || reader.Position >= positionEndOfAttributeGroup)
				{
					return;
				}
				LastUpgradeAttemptUtcTicks = Primitives.ReadUInt(reader);
				if (reader.Position >= positionEndOfAttributeGroup)
				{
					return;
				}
				LastFailedAttemptUtcTicks = Primitives.ReadUInt(reader);
				if (reader.Position >= positionEndOfAttributeGroup)
				{
					return;
				}
				CountOfFailedAttempts = Primitives.ReadUInt(reader);
				if (reader.Position >= positionEndOfAttributeGroup)
				{
					return;
				}
				PreUpgradeKnowledge = Primitives.ReadAtom(reader);
				if (reader.Position < positionEndOfAttributeGroup)
				{
					PostUpgradeKnowledge = Primitives.ReadAtom(reader);
					if (reader.Position < positionEndOfAttributeGroup)
					{
						NonRetryableError = Primitives.ReadUInt(reader);
					}
				}
			}
		}

		private const ulong OneNoteUpgradeTelemetryBlobId = 1uL;

		public static readonly Knowledge VersionKnowledgePostFileSchemaUpgrade = InitializeKnowledgeWithExtendedGuid(SPStaticGuids.VersionIdPostFileSchemaUpgrade);

		public static readonly Knowledge VersionKnowledgePostBlobStoreUpgrade = InitializeKnowledgeWithExtendedGuid(SPStaticGuids.VersionIdPostBlobStoreUpgrade);

		private static readonly IdNamespace IdNamespace = new IdNamespace { 
		{
			typeof(SerializedUpgradeTelemetryBlobElement),
			1
		} };

		private bool _initialized;

		private SPFile _spFile;

		private DisposalEscrow _escrow;

		public ulong LastUpgradeAttemptUtcTicks { get; set; }

		public double UpgradeDurationInMilliseconds { get; set; }

		public ulong LastFailedAttemptUtcTicks { get; set; }

		public ulong CountOfFailedAttempts { get; set; }

		public ulong NonRetryableError { get; set; }

		public Knowledge PreUpgradeKnowledge { get; set; }

		public Knowledge PostUpgradeKnowledge { get; set; }

		public bool UpgradeSucceeded { get; set; }

		private static Knowledge InitializeKnowledgeWithExtendedGuid(ExtendedGuid eguid)
		{
			OpaqueKnowledge.Builder builder = new OpaqueKnowledge.Builder();
			builder.SetData(eguid, Atom.Empty);
			return new Knowledge(builder.FinishBuild());
		}

		public UpgradeTelemetry(SPFile file, DisposalEscrow escrow, bool isNew = false)
		{
			_spFile = file;
			_escrow = escrow;
			Load(isNew);
		}

		public UpgradeTelemetry(SPFile file, UpgradeTelemetry source, DisposalEscrow escrow)
		{
			if (source == null)
			{
				Log.Write(Log.Tag.Host, Log.Level.Error, "Can't clone from a null telemetry source.");
				throw new InvalidOperationException();
			}
			_spFile = file;
			_escrow = escrow;
			LastUpgradeAttemptUtcTicks = source.LastUpgradeAttemptUtcTicks;
			UpgradeDurationInMilliseconds = source.UpgradeDurationInMilliseconds;
			LastFailedAttemptUtcTicks = source.LastFailedAttemptUtcTicks;
			CountOfFailedAttempts = source.CountOfFailedAttempts;
			NonRetryableError = source.NonRetryableError;
			PreUpgradeKnowledge = source.PreUpgradeKnowledge;
			PostUpgradeKnowledge = source.PostUpgradeKnowledge;
			UpgradeSucceeded = source.UpgradeSucceeded;
			_initialized = true;
		}

		private void Load(bool isNew)
		{
			if (isNew)
			{
				_initialized = true;
				return;
			}
			try
			{
				HostBlobStore.BlobQuery blobQuery = new HostBlobStore.BlobQuery();
				blobQuery.HostBlobId = 1uL;
				HostBlobStore.BlobQuery blobQuery2 = blobQuery;
				GetHostBlobStore().ExecuteQuery(blobQuery2);
				if (blobQuery2.QueriedBlob == null)
				{
					Log.Write(Log.Tag.Host, Log.Level.Verbose, "No upgrade telemetry data found.");
					PreUpgradeKnowledge = null;
					PostUpgradeKnowledge = null;
				}
				else
				{
					Log.Write(Log.Tag.Host, Log.Level.Verbose, "Found upgrade telemetry data.");
					using (new PushIdNamespace(IdNamespace))
					{
						SerializedUpgradeTelemetryBlobElement serializedUpgradeTelemetryBlobElement = Serialization.ReadElement<SerializedUpgradeTelemetryBlobElement>(blobQuery2.QueriedBlob.Data, 0uL);
						LastUpgradeAttemptUtcTicks = LastUpgradeAttemptUtcTicks;
						LastFailedAttemptUtcTicks = serializedUpgradeTelemetryBlobElement.LastFailedAttemptUtcTicks;
						CountOfFailedAttempts = serializedUpgradeTelemetryBlobElement.CountOfFailedAttempts;
						PreUpgradeKnowledge = DeserializeKnowledge(serializedUpgradeTelemetryBlobElement.PreUpgradeKnowledge);
						PostUpgradeKnowledge = DeserializeKnowledge(serializedUpgradeTelemetryBlobElement.PostUpgradeKnowledge);
						NonRetryableError = serializedUpgradeTelemetryBlobElement.NonRetryableError;
					}
				}
				_initialized = true;
			}
			catch (Exception ex)
			{
				Log.Write(Log.Tag.Host, Log.Level.Info, "Failed to load upgrade telemetry data with exception {0}.", ex.ToString());
				_initialized = false;
			}
		}

		public void Save()
		{
			if (!_initialized)
			{
				return;
			}
			try
			{
				using (new PushIdNamespace(IdNamespace))
				{
					Log.Write(Log.Tag.Host, Log.Level.Verbose, "Saving upgrade telemetry data.");
					AtomBuilder atomBuilder = new AtomBuilder();
					SerializationWriter serializationWriter = new SerializationWriter(atomBuilder);
					SerializedUpgradeTelemetryBlobElement serializedUpgradeTelemetryBlobElement = new SerializedUpgradeTelemetryBlobElement();
					serializedUpgradeTelemetryBlobElement.LastUpgradeAttemptUtcTicks = LastUpgradeAttemptUtcTicks;
					serializedUpgradeTelemetryBlobElement.LastFailedAttemptUtcTicks = LastFailedAttemptUtcTicks;
					serializedUpgradeTelemetryBlobElement.CountOfFailedAttempts = CountOfFailedAttempts;
					serializedUpgradeTelemetryBlobElement.PreUpgradeKnowledge = SerializeKnowledge(PreUpgradeKnowledge);
					serializedUpgradeTelemetryBlobElement.PostUpgradeKnowledge = SerializeKnowledge(PostUpgradeKnowledge);
					serializedUpgradeTelemetryBlobElement.NonRetryableError = NonRetryableError;
					SerializedUpgradeTelemetryBlobElement element = serializedUpgradeTelemetryBlobElement;
					serializationWriter.WriteStart(element);
					serializationWriter.WriteEnd(element);
					serializationWriter.Flush();
					HostBlobStore.Update update = GetHostBlobStore().CreateUpdate();
					update.PutBlob(1uL, atomBuilder.FinishBuild(), BlobChangeFrequency.Infrequent, BlobTag.General);
					update.Commit();
					Log.Write(Log.Tag.Host, Log.Level.Verbose, "Successfully saved upgrade telemetry data.");
				}
			}
			catch (Exception ex)
			{
				Log.Write(Log.Tag.Host, Log.Level.Verbose, "Failed to save upgrade telemetry data. {0}", ex.ToString());
			}
			finally
			{
				_initialized = false;
			}
		}

		private HostBlobStore GetHostBlobStore()
		{
			using SPFileStreamManager sPFileStreamManager = new SPFileStreamManager(254, _spFile.Web.Site.ContentDatabase.Id);
			return new SPFileStreamHostBlobStore(sPFileStreamManager.CreateStoreForDoc(_spFile), _escrow, new SPFileStreamHostBlobStore.Config
			{
				AllowInterleavedPuts = true
			});
		}

		private Atom SerializeKnowledge(Knowledge knowledge)
		{
			AtomBuilder atomBuilder = new AtomBuilder();
			StreamObjectWriter streamObjectWriter = new StreamObjectWriter(atomBuilder);
			BinaryKnowledgeSerializer.Serialize(knowledge, streamObjectWriter);
			return atomBuilder.FinishBuild();
		}

		private Knowledge DeserializeKnowledge(Atom knowledgeAtom)
		{
			StreamObjectParser parser = new StreamObjectParser(knowledgeAtom, 16u);
			return BinaryKnowledgeSerializer.Deserialize(parser);
		}
	}

	private const uint onenoteUpgradeLockTimeoutInMinutes = 30u;

	private const string zeroByteFileTagKey = "vti_ZeroByteFileIsOverwriteable";

	private const string lastPutErrorValueKey = "vti_LastPutErrorValue";

	private const string lastFailedPutUtcTicksKey = "vti_LastFailedPutUtcTicks";

	private const string putErrorCountKey = "vti_PutErrorCount";

	private const string timeOfLastOneNoteVersionCreation = "vti_TimeOfLastOneNoteVersionCreation";

	public const string timeOfLastCobaltVersionCreation = "vti_TimeOfLastCobaltVersionCreation";

	private static Guid mrtStoreWaterlineSalt = new Guid("46DE661D-5AA7-4b17-8B97-3520BB89F0AA");

	public static readonly DataElementId NonOdbContentId = new DataElementId(SPStaticGuids.NonOdbContent);

	private SPFile m_spFile;

	private DisposalEscrow m_disposalEscrow;

	public SPFileSaveBinaryParameters SaveBinaryParams { get; set; }

	public SPFile SpFile
	{
		get
		{
			return m_spFile;
		}
		set
		{
			m_spFile = value;
		}
	}

	private static bool IsFileSchemaCurrent(string name, CobaltFilePartition.Schema fileSchema, bool isGenericFda, out bool isVirtual)
	{
		isVirtual = false;
		switch (fileSchema)
		{
		case CobaltFilePartition.Schema.Unknown:
		case CobaltFilePartition.Schema.StreamBlobVirtual:
			isVirtual = true;
			return false;
		case CobaltFilePartition.Schema.ShreddedCobalt:
			if (IsOneNoteFileType(name))
			{
				if (!isGenericFda)
				{
					return true;
				}
				break;
			}
			return true;
		}
		return false;
	}

	private void AddUpgradeTelemetry(QueryChangesRequest requestAsQuery, UpgradeTelemetry upgradeTelemetry)
	{
		if (!requestAsQuery.Input.Knowledge.KnowsTheSameOrMore(UpgradeTelemetry.VersionKnowledgePostBlobStoreUpgrade) && (!requestAsQuery.Input.Knowledge.KnowsTheSameOrMore(UpgradeTelemetry.VersionKnowledgePostFileSchemaUpgrade) || m_spFile.StreamSchema.GetHostBlobStoreSchema() == HostBlobStoreSchema.RtmTagging))
		{
			if (upgradeTelemetry == null)
			{
				upgradeTelemetry = new UpgradeTelemetry(m_spFile, m_disposalEscrow);
			}
			Knowledge knowledge = requestAsQuery.Input.Knowledge;
			if (knowledge.KnowsTheSameOrMore(upgradeTelemetry.PreUpgradeKnowledge))
			{
				Log.Write(Log.Tag.Host, Log.Level.Verbose, "Add knowledge of upgraded store.");
				requestAsQuery.Input.Knowledge = Knowledge.Merge(knowledge, upgradeTelemetry.PostUpgradeKnowledge);
			}
			else
			{
				Log.Write(Log.Tag.Host, Log.Level.Verbose, "Not adding knowledge of upgraded store because the client wasn't in sync.");
			}
		}
	}

	private void UpgradeHostBlobStoreIfNeeded(SPFile file)
	{
		try
		{
			if (!file.Exists || file.StreamSchema.GetHostBlobStoreSchema() == HostBlobStoreSchema.RtmTagging || !IsFileSchemaCurrent(file.Name, file.StreamSchema.GetCobaltFileSchema(), file.StreamSchema.GetCellSchemaIsGenericFda(), out var _))
			{
				return;
			}
			using (new LogScope(Log.Tag.Host, Log.Level.Info, "Attempt host blob store upgrade of {0}/{1}", file.Web.Url, file.Url))
			{
				UpgradeTelemetry upgradeTelemetry = new UpgradeTelemetry(file, m_disposalEscrow, isNew: true);
				upgradeTelemetry.LastUpgradeAttemptUtcTicks = (ulong)DateTime.UtcNow.Ticks;
				UpgradeTelemetry upgradeTelemetry2 = upgradeTelemetry;
				GetContentPartitionBackingStore(0, out var hostBlobStore, out var updateCallback, out var _, out var _);
				SPHostBlobStore sPHostBlobStore = hostBlobStore as SPHostBlobStore;
				CobaltFilePartitionPullCommit cobaltFilePartitionPullCommit = new CobaltFilePartitionPullCommit(deferredAccess: false, m_disposalEscrow);
				IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartitionPullCommit, sPHostBlobStore, updateCallback, null, CobaltFilePartition.Schema.ShreddedCobalt, newFile: false, m_spFile.NewDocId, sPHostBlobStore.SourceCellSchemaIsGenericFda);
				Roundtrip roundtrip = cobaltFilePartitionPullCommit.CobaltEndpoint.CreateRoundtrip();
				QueryChangesRequest queryChangesRequest = roundtrip.QueryChanges();
				roundtrip.Execute();
				roundtrip.ThrowIfAnyError();
				upgradeTelemetry2.PreUpgradeKnowledge = new Knowledge(queryChangesRequest.Output.LearnedKnowledge.GetContainedKnowledge<SerialNumberKnowledge>());
				CobaltFilePartitionPullCommit cobaltFilePartitionPullCommit2 = new CobaltFilePartitionPullCommit(deferredAccess: false, m_disposalEscrow);
				IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartitionPullCommit2, sPHostBlobStore, updateCallback, null, CobaltFilePartition.Schema.ShreddedCobalt, newFile: true, m_spFile.NewDocId, sPHostBlobStore.SourceCellSchemaIsGenericFda, null, CobaltFilePartition.FileDataExclusion.NoExclusion, safeToReturnUpdatedWaterlinesForPutChanges: true, notPersistChangeToMainStore: false, !SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash));
				Roundtrip roundtrip2 = cobaltFilePartitionPullCommit2.CobaltEndpoint.CreateRoundtrip();
				PutChangesRequest putChangesRequest = roundtrip2.PutChanges();
				putChangesRequest.Input = new PutChangesRequest.InputType
				{
					StorageIndexIdExpected = DataElementId.Nil,
					StorageIndexId = queryChangesRequest.Output.StorageIndexId
				};
				roundtrip2.RequestDataElementCollection.AddDataElements(roundtrip.ResponseDataElementCollection);
				roundtrip2.Execute();
				roundtrip2.ThrowIfAnyError();
				SPFileStreamManager sPFileStreamManager = new SPFileStreamManager(0, initedFromNativeCode: false, HostBlobStoreSchema.RtmTagging, m_spFile.Web.Site.ContentDatabase.Id);
				m_disposalEscrow.Add(sPFileStreamManager);
				CobaltStream outputCobaltStream = new CobaltStream(cobaltFilePartitionPullCommit2, sPFileStreamManager.UserAgent);
				sPFileStreamManager.SetOutputCobaltStream(outputCobaltStream);
				SPFileSaveBinaryParameters saveBinaryParams = new SPFileSaveBinaryParameters
				{
					FileStreamManager = sPFileStreamManager,
					IsBackgroundSave = true,
					CheckRequiredFields = false,
					CreateVersion = false,
					LockIdMatch = file.LockId,
					PartitionsToDelete = null,
					CellStoragePartitionsToDelete = null,
					FailIfRequiredCheckout = false,
					ThrowOnVirusFound = false,
					NewVirusVendorId = file.VirusVendorId,
					NewVirusStatus = file.VirusStatus,
					NewVirusInfo = file.VirusInfo,
					NewVirusInfoEx = file.VirusInfoEx
				};
				SecurityContext.RunAsProcess(delegate
				{
					file.SaveBinary(null, saveBinaryParams);
				});
				Log.Write(Log.Tag.Host, Log.Level.Info, "Successfully upgraded blob store of {0}/{1}", file.Web.Url, file.Url);
				upgradeTelemetry2.UpgradeDurationInMilliseconds = new TimeSpan(DateTime.UtcNow.Ticks - (long)upgradeTelemetry2.LastUpgradeAttemptUtcTicks).TotalMilliseconds;
				ulong outNextBSN = (ulong)saveBinaryParams.OutNextBSN;
				WaterlineKnowledge waterlineKnowledge = new WaterlineKnowledge();
				waterlineKnowledge.Waterlines.Add(new ExtendedGuid(Guid.Empty, 1u), outNextBSN);
				waterlineKnowledge.Waterlines.Add(new ExtendedGuid(Guid.Empty, 2u), outNextBSN);
				upgradeTelemetry2.PostUpgradeKnowledge = Knowledge.Merge(putChangesRequest.Output.ResultantKnowledge, new Knowledge(waterlineKnowledge));
				upgradeTelemetry2.UpgradeSucceeded = true;
				upgradeTelemetry2.Save();
			}
		}
		catch (Exception ex)
		{
			Log.Write(Log.Tag.Host, Log.Level.Info, "Failed to upgrade blob store schema for {0}/{1} due to {2}", file.Web.Url, file.Url, ex.ToString());
		}
	}

	private void UpgradeIfNeeded(ref HostBlobStore hostBlobStore, ref IHostBlobStoreUpdateCallback updateCallback, ref string etagReturn, ref ulong currentStreamLength, out UpgradeTelemetry upgradeTelemetry)
	{
		upgradeTelemetry = null;
		SPHostBlobStore sPHostBlobStore = hostBlobStore as SPHostBlobStore;
		if (IsFileSchemaCurrent(m_spFile.Name, sPHostBlobStore.SourceFileSchema, sPHostBlobStore.SourceCellSchemaIsGenericFda, out var isVirtual) || isVirtual)
		{
			if (m_spFile.StreamSchema.GetCobaltFileSchema() != CobaltFilePartition.Schema.ShreddedCobalt)
			{
				m_spFile.Dirty();
			}
			return;
		}
		try
		{
			Upgrade(sPHostBlobStore, updateCallback, out upgradeTelemetry);
			GetContentPartitionBackingStore(0, out hostBlobStore, out updateCallback, out etagReturn, out currentStreamLength);
			ULS.SendTraceTag(6940496u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Upgrading succeeded for {0}. Proceeding to execute client request.", m_spFile.Url);
		}
		catch (Exception exc)
		{
			ProcessUpgradeFailure(exc, upgradeTelemetry);
		}
	}

	private void Upgrade(SPHostBlobStore spHostBlobStore, IHostBlobStoreUpdateCallback updateCallback, out UpgradeTelemetry upgradeTelemetry)
	{
		upgradeTelemetry = null;
		UpgradeTelemetry upgradeTelemetry2 = null;
		try
		{
			if (IsOneNoteFileType(m_spFile.Name))
			{
				using (new LogScope(Log.Tag.Host, Log.Level.Info, "Attempt to upgrade {0}/{1}", m_spFile.Web.Url, m_spFile.Url))
				{
					using DisposableUpgradeSemaphore disposableUpgradeSemaphore = new DisposableUpgradeSemaphore();
					if (!IsOneNoteToc(m_spFile.Name) && !disposableUpgradeSemaphore.Enter())
					{
						throw new ErrorException(new Error(ErrorValue.UpgradeThrottledMaxNotebooks, "Request required upgrading a notebook. It is throttled because there are too many simultaneous OneNote upgrades running on this WFE. The limit is currently set at " + 1.ToString(CultureInfo.InvariantCulture) + "."));
					}
					upgradeTelemetry2 = new UpgradeTelemetry(m_spFile, m_disposalEscrow);
					if (upgradeTelemetry2.NonRetryableError != 0)
					{
						throw new ErrorException(new Error((ErrorValue)upgradeTelemetry2.NonRetryableError));
					}
					string text = "OneNoteUpgrade by " + m_spFile.Web.CurrentUser.LoginName + " - " + Guid.NewGuid();
					try
					{
						if (!m_spFile.RequiresCheckout && m_spFile.CheckedOutByUser == null && m_spFile.EffectiveRawPermissions.HasFlag(SPBasePermissions.EditListItems) && !m_spFile.Web.Site.ReadOnlyMode)
						{
							m_spFile.Lock(SPFile.SPLockType.Exclusive, text, new TimeSpan(0, 30, 0));
						}
						UpgradeOneNoteFile(m_spFile, upgradeTelemetry2);
					}
					finally
					{
						if (m_spFile.LockId == text)
						{
							m_spFile.ReleaseLock(text);
						}
					}
				}
			}
			else
			{
				CobaltFilePartitionPullCommit cobaltFilePartitionPullCommit = new CobaltFilePartitionPullCommit(deferredAccess: false, m_disposalEscrow);
				IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartitionPullCommit, spHostBlobStore, updateCallback, null, spHostBlobStore.SourceFileSchema, newFile: false, m_spFile.NewDocId, true, null, CobaltFilePartition.FileDataExclusion.NoExclusion, safeToReturnUpdatedWaterlinesForPutChanges: true, notPersistChangeToMainStore: false, !SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash));
				cobaltFilePartitionPullCommit.ConvertToSchema(CobaltFilePartition.Schema.ShreddedCobalt);
				SaveUpgradedFile(cobaltFilePartitionPullCommit, m_spFile);
			}
			m_spFile.Dirty();
		}
		finally
		{
			if (upgradeTelemetry2 != null)
			{
				upgradeTelemetry = new UpgradeTelemetry(m_spFile, upgradeTelemetry2, m_disposalEscrow);
			}
		}
	}

	private void UpgradeOneNoteFile(SPFile file, UpgradeTelemetry upgradeTelemetry)
	{
		bool flag = false;
		int num = 0;
		if (upgradeTelemetry.CountOfFailedAttempts > 30)
		{
			if (DateTime.UtcNow.Subtract(new DateTime((long)upgradeTelemetry.LastUpgradeAttemptUtcTicks)).TotalMinutes <= 1440.0)
			{
				flag = true;
				num = 1440;
			}
		}
		else if (upgradeTelemetry.CountOfFailedAttempts > 15 && DateTime.UtcNow.Subtract(new DateTime((long)upgradeTelemetry.LastUpgradeAttemptUtcTicks)).TotalMinutes <= 60.0)
		{
			flag = true;
			num = 60;
		}
		if (flag)
		{
			Error error = new Error(ErrorValue.UpgradeThrottled, "Upgrade throttled due to too many failed attempts. Allowing 1 per " + num.ToString(CultureInfo.InvariantCulture) + " minutes.");
			error.ChainedError = new Error(ErrorValue.TooManyFailedUpgradeAttempts);
			Error error2 = error;
			throw new ErrorException(error2);
		}
		upgradeTelemetry.LastUpgradeAttemptUtcTicks = (ulong)DateTime.UtcNow.Ticks;
		NonExecutingRoundtrip nonExecutingRoundtrip = new NonExecutingRoundtrip();
		QueryChangesRequest queryChangesRequest = nonExecutingRoundtrip.QueryChanges();
		queryChangesRequest.Input = new QueryChangesRequest.InputType();
		object context;
		Atom bytes = nonExecutingRoundtrip.SerializeInputToProtocol(ProtocolVersion.FssHttpB, out context);
		Guid partitionID = Guid.Empty;
		Stream stream = SPUtility.ExecuteCellStorageBinaryRequest(file, file.Exists, new StreamFromBytes(bytes, 0uL), ref partitionID, file.Web.CurrentUser.LoginName, 30L, coldOnly: false);
		m_disposalEscrow.Add(stream);
		nonExecutingRoundtrip.DeserializeOutputFromProtocol(Atom.CreateFromStream(stream), context);
		if (queryChangesRequest.Error != null)
		{
			if (ErrorValue.IncompatibleOldStorage.Equals(queryChangesRequest.Error.ErrorValue))
			{
				byte[] array = new byte[4];
				Array.Clear(array, 0, 4);
				try
				{
					using Stream stream2 = file.OpenBinaryStream(SPOpenBinaryOptions.Unprotected);
					if (stream2 != null && stream2.Length > 68)
					{
						stream2.Seek(64L, SeekOrigin.Begin);
						stream2.Read(array, 0, 4);
					}
				}
				catch (Exception)
				{
				}
				ULS.SendTraceTag(6940500u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Upgrade OneNote file failed. FileFormatVersion: {0:G}; StreamSchema: {1:G};", BitConverter.ToUInt32(array, 0), (uint)file.StreamSchema);
			}
			throw new ErrorException(queryChangesRequest.Error);
		}
		if (queryChangesRequest.Output.LearnedKnowledge.KnowsNothing)
		{
			throw new ErrorException(new Error(ErrorValue.QueryReturnsNothingToUpgrade, "Upgrade failed because the query to the file returned nothing."));
		}
		GetContentPartitionBackingStore(0, out var hostBlobStore, out var updateCallback, out var _, out var _);
		CobaltFilePartitionPullCommit cobaltFilePartitionPullCommit = new CobaltFilePartitionPullCommit(deferredAccess: false, m_disposalEscrow);
		IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartitionPullCommit, hostBlobStore, updateCallback, null, CobaltFilePartition.Schema.ShreddedCobalt, newFile: true, m_spFile.NewDocId, false);
		Roundtrip roundtrip = cobaltFilePartitionPullCommit.CobaltEndpoint.CreateRoundtrip();
		PutChangesRequest putChangesRequest = roundtrip.PutChanges();
		putChangesRequest.Input = new PutChangesRequest.InputType
		{
			StorageIndexIdExpected = DataElementId.Nil,
			StorageIndexId = queryChangesRequest.Output.StorageIndexId
		};
		roundtrip.RequestDataElementCollection.AddDataElements(nonExecutingRoundtrip.ResponseDataElementCollection);
		roundtrip.Execute();
		roundtrip.ThrowIfAnyError();
		SaveUpgradedFile(cobaltFilePartitionPullCommit, file);
		Log.Write(Log.Tag.Host, Log.Level.Verbose, "Deleting thicket folder files.");
		DeleteThicketFolder(file);
		upgradeTelemetry.PreUpgradeKnowledge = new Knowledge(queryChangesRequest.Output.LearnedKnowledge.GetContainedKnowledge<SerialNumberKnowledge>());
		WaterlineKnowledge waterlineKnowledge = new WaterlineKnowledge();
		ulong nextBSN = (ulong)file.NextBSN;
		Guid guid = new Guid((from b in file.UniqueId.ToByteArray()
			select (byte)(b ^ 0xFF)).ToArray());
		waterlineKnowledge.Waterlines.Add(new ExtendedGuid(guid, 1u), nextBSN);
		waterlineKnowledge.Waterlines.Add(new ExtendedGuid(guid, 2u), nextBSN);
		upgradeTelemetry.PostUpgradeKnowledge = Knowledge.Merge(putChangesRequest.Output.ResultantKnowledge, new Knowledge(waterlineKnowledge));
		upgradeTelemetry.UpgradeDurationInMilliseconds = new TimeSpan(DateTime.UtcNow.Ticks - (long)upgradeTelemetry.LastUpgradeAttemptUtcTicks).TotalMilliseconds;
		upgradeTelemetry.UpgradeSucceeded = true;
		upgradeTelemetry.Save();
	}

	private void DeleteThicketFolder(SPFile file)
	{
		string name = file.Name;
		string text = (Path.HasExtension(name) ? Path.GetFileNameWithoutExtension(name) : name);
		text += (IsOneNoteToc(name) ? "_onetoc2files" : "_onefiles");
		try
		{
			SPWeb web = file.Web;
			text = web.GetWebRelativeUrl(text, file.ParentFolder, includeQueryString: true, canonicalizeUrl: true);
			web.GetFolder(text).Delete();
		}
		catch (Exception e)
		{
			LogUpgradeException(e);
		}
	}

	private void SaveUpgradedFile(CobaltFilePartitionPullCommit cobaltFilePartition, SPFile file)
	{
		byte partition = file.FileFragmentManager.GetFileFragmentPartition(SPFileFragmentManager.s_Partition0.ToString("D")).privateToByte();
		SPFileStreamManager sPFileStreamManager = new SPFileStreamManager(partition, initedFromNativeCode: false, HostBlobStoreSchema.RtmTagging, file.Web.Site.ContentDatabase.Id);
		m_disposalEscrow.Add(sPFileStreamManager);
		CobaltStream inputCobaltStream = new CobaltStream(cobaltFilePartition, sPFileStreamManager.UserAgent);
		sPFileStreamManager.SetInputCobaltStream(inputCobaltStream);
		try
		{
			file.UndirtyStream(sPFileStreamManager);
		}
		catch (Exception innerException)
		{
			throw new ErrorException(new Error(ErrorValue.StoreBusyRetryLater, "Saving to new file schema failed."), innerException);
		}
		Log.Write(Log.Tag.Host, Log.Level.Verbose, "Deleting FFM.");
		file.SaveFFM(null, 0, 0, failIfExists: false, null, null);
	}

	private void ProcessUpgradeFailure(Exception exc, UpgradeTelemetry upgradeTelemetry)
	{
		if (exc is SPFileLockException)
		{
			ErrorException ex = new ErrorException(new Error(ErrorValue.StoreBusyRetryLater, "Unable to upgrade because file is locked."), exc);
			LogUpgradeException(ex);
			throw ex;
		}
		LogUpgradeException(exc);
		if (upgradeTelemetry == null)
		{
			ULS.SendTraceTag(6940501u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Not recording upgrade failure because telemetry information are missing.");
		}
		else
		{
			upgradeTelemetry.LastFailedAttemptUtcTicks = (ulong)DateTime.UtcNow.Ticks;
			upgradeTelemetry.CountOfFailedAttempts++;
			if (exc is ErrorException ex2 && (ex2.Error.ErrorValue == ErrorValue.IncompatibleOldStorage || ex2.Error.ErrorValue == ErrorValue.UpgradeFailedFileTooLarge))
			{
				upgradeTelemetry.NonRetryableError = (ulong)ex2.Error.ErrorValue;
			}
			upgradeTelemetry.Save();
		}
		if (exc is UnauthorizedAccessException)
		{
			throw new ErrorException(new Error(ErrorValue.UpgradeFailedInsufficientPermissions));
		}
		throw exc;
	}

	private void LogUpgradeException(Exception e)
	{
		ULS.SendTraceTag(6940502u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Upgrading {0}/{1} encountered a potentially non fatal error. {2}", m_spFile.Web.Url, m_spFile.Url, e.ToString());
	}

	public StsCellRequestProcessor(DisposalEscrow disposalEscrow)
	{
		m_disposalEscrow = disposalEscrow;
	}

	public override bool HandlesRequest(Request request)
	{
		if (request.RequestCategory != RequestCategory.Cell)
		{
			return request.RequestCategory == RequestCategory.Stream;
		}
		return true;
	}

	protected override void OnExecuteRequest(Request request)
	{
		using (ComponentMonitor.Create(ComponentId.SharePoint))
		{
			using (new LogScope(Log.Tag.Host, Log.Level.Verbose, Log.LogFlags.LogElapsedTime, "StsCellRequestProcessor"))
			{
				using (new SPMonitoredScope("StsCellRequestProcessor", 15000u, new SPSqlQueryCounter(), new SPExecutionTimeCounter()))
				{
					FilePartitionId filePartitionId = FilePartitionId.Content;
					try
					{
						if (m_spFile == null)
						{
							request.SetCompletedWithError(new Error(ErrorValue.Unknown));
							return;
						}
						if (request is PutChangesRequest && !m_spFile.Exists && !m_spFile.ParentFolder.Exists)
						{
							request.SetCompletedWithError(CobaltUtils.MapHResultToCobaltError(-2147024893));
							return;
						}
						request.ServerDiagnosticOption.Output.CorrelationId = ULS.CorrelationGet().ToString();
						filePartitionId = request.PartitionId;
						if (request.ResponseDataElementCollection.TrackingGroupIds)
						{
							request.ResponseDataElementCollection.CurrentGroupId = request.RequestBatch.LastRequestIdTracker.GetGroupForRequest(request);
						}
						if (filePartitionId == FilePartitionId.O14EditorsTable)
						{
							ProcessEditorsTableCellRequest(request, m_spFile);
						}
						else if (filePartitionId == FilePartitionId.Content)
						{
							ProcessContentCellRequest(request, SaveBinaryParams);
						}
						else
						{
							ProcessCellRequestToAlternatePartition(request, filePartitionId, !m_spFile.Exists);
						}
					}
					catch (ErrorException ex)
					{
						if (!request.Completed)
						{
							request.SetCompletedWithError(ex.Error);
						}
					}
					catch (UnauthorizedAccessException ex2)
					{
						ULS.SendTraceTag(6940608u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Partition {0} request failed with UnauthorizedAccessException: {1}", filePartitionId, ex2.Message);
						if (!request.Completed)
						{
							request.SetCompletedWithError(new Error(CobaltUtils.AccessDeniedError((m_spFile != null) ? m_spFile.Web.Site : null, request)));
						}
					}
					catch (SPException ex3)
					{
						ULS.SendTraceTag(6940609u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Partition {0} request failed with SPException error code {1}", filePartitionId, ex3.ErrorCode);
						Error completedWithError = CobaltCoreHostServices.Instance.MapExceptionToCobaltError(ex3, request);
						if (!request.Completed)
						{
							request.SetCompletedWithError(completedWithError);
						}
					}
					catch (Exception e)
					{
						CobaltCoreHostServices.Instance.CompleteRequestWithError(request, e);
					}
				}
			}
		}
	}

	internal void ProcessContentCellRequest(Request request, SPFileSaveBinaryParameters saveBinaryParams)
	{
		SPFileSaveBinaryParameters sPFileSaveBinaryParameters = saveBinaryParams;
		if (sPFileSaveBinaryParameters == null)
		{
			SPFileSaveBinaryParameters sPFileSaveBinaryParameters2 = new SPFileSaveBinaryParameters();
			sPFileSaveBinaryParameters2.AutoCheckoutOnInvalidData = false;
			sPFileSaveBinaryParameters = sPFileSaveBinaryParameters2;
		}
		saveBinaryParams = sPFileSaveBinaryParameters;
		QueryChangesRequest queryChangesRequest = request as QueryChangesRequest;
		bool exists = m_spFile.Exists;
		if (queryChangesRequest != null && !exists)
		{
			CobaltThrottlingUtils.ThrottleFileNotFoundErrorTrackingIfNeeded(request, m_spFile);
		}
		string etagReturn = null;
		bool haveOnlyDemotionChanges = false;
		SPFile.SPLockType lockType = ((!request.WssCellRequestOption.Input.ExclusiveLockId.HasValue) ? SPFile.SPLockType.None : SPFile.SPLockType.Exclusive);
		if (TryShortcutQueryChangesNoChanges(queryChangesRequest, FilePartitionId.Content, m_spFile))
		{
			etagReturn = m_spFile.ETag;
			CellRequestConciseLoggingMetrics metrics = request.GetMetrics<CellRequestConciseLoggingMetrics>();
			if (metrics != null)
			{
				metrics.OldFileSize = (exists ? m_spFile.Length : 0);
			}
		}
		else
		{
			uint num = (request.WssCellRequestOption.Input.Timeout.HasValue ? request.WssCellRequestOption.Input.Timeout.Value : 0u);
			uint timeoutInMinutes = Math.Max(1u, num / 60);
			string clientFileId = request.WssCellRequestOption.Input.ClientFileId;
			string exclusiveLockId = (request.WssCellRequestOption.Input.ExclusiveLockId.HasValue ? request.WssCellRequestOption.Input.ExclusiveLockId.Value.ToString() : null);
			if (saveBinaryParams.ETagMatch == null)
			{
				saveBinaryParams.ETagMatch = request.WssCellRequestOption.Input.Etag;
			}
			string contentChangeUnit = request.WssCellRequestOption.Input.ContentChangeUnit;
			bool expectNoFileExists = request.WssCellRequestOption.Input.ExpectNoFileExists.HasValue && request.WssCellRequestOption.Input.ExpectNoFileExists.Value;
			bool shouldReturnDisambiguatedFileName = request.RoundtripOptions.Option<GenericRoundtripOption>().Input.ShouldReturnDisambiguatedFileName.HasValue && request.RoundtripOptions.Option<GenericRoundtripOption>().Input.ShouldReturnDisambiguatedFileName.Value;
			DateTime? lastModifiedTime = request.WssCellRequestOption.Input.LastModifiedTime;
			if (IntegrationUtils.GetTargetFileSchema() != CobaltFilePartition.Schema.ShreddedCobalt)
			{
				ULS.SendTraceTag(6940612u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Current Target Schema {0} is invalid for cobalt requests.", IntegrationUtils.GetTargetFileSchema());
				throw new ErrorException(new Error(ErrorValue.RequestNotSupported, string.Concat("Target Schema ", IntegrationUtils.GetTargetFileSchema(), " is invalid.")));
			}
			ulong currentStreamLength = 0uL;
			UpgradeTelemetry upgradeTelemetry = null;
			IHostBlobStoreUpdateCallback updateCallback;
			bool backingStoreIsTemporaryForNewFile;
			HostBlobStore spBackingStore = GetSpBackingStore(request, exists, out updateCallback, ref etagReturn, ref currentStreamLength, ref upgradeTelemetry, out backingStoreIsTemporaryForNewFile);
			bool flag = !IsOneNoteFileType(m_spFile.Name);
			if (exists)
			{
				using (new LogScope(Log.Tag.Host, Log.Level.Verbose, "Checking cell schema"))
				{
					flag = m_spFile.StreamSchema.GetCellSchemaIsGenericFda();
					if (m_spFile.StreamSchema.GetCobaltFileSchema() != CobaltFilePartition.Schema.ShreddedCobalt)
					{
						throw new ErrorException(new Error(ErrorValue.RequestNotSupported, "File schema doesn't support Cobalt request to the content partition."));
					}
				}
			}
			if (queryChangesRequest != null)
			{
				DoQueryChanges(queryChangesRequest, exists, currentStreamLength, upgradeTelemetry, spBackingStore, flag, saveBinaryParams.ETagMatch, out haveOnlyDemotionChanges);
			}
			else if (request is PutChangesRequest || request.RequestCategory == RequestCategory.Stream)
			{
				DoPutChanges(request, exists, ref etagReturn, expectNoFileExists, currentStreamLength, ref spBackingStore, backingStoreIsTemporaryForNewFile, flag, contentChangeUnit, clientFileId, request as PutChangesRequest, updateCallback, exclusiveLockId, lockType, timeoutInMinutes, lastModifiedTime, shouldReturnDisambiguatedFileName, request is CommitStreamUpdateRequest, saveBinaryParams);
			}
			else if (request is QueryExpectedAccessRequest queryExpectedAccessRequest)
			{
				DoQueryExpectedAccess(queryExpectedAccessRequest);
			}
			else if (request is AllocateExtendedGuidRangeRequest allocateExtendedGuidRangeRequest)
			{
				DoAllocateExtendedGuidRange(allocateExtendedGuidRangeRequest, exists, spBackingStore, flag);
			}
			else if (request is ConfigurationRequest)
			{
				UpgradeHostBlobStoreIfNeeded(m_spFile);
				request.SetCompletedSuccessfully();
			}
			else
			{
				CobaltFilePartition cobaltFilePartition = new CobaltFilePartition(deferredAccess: false, m_disposalEscrow);
				cobaltFilePartition.Configure(null, spBackingStore, null, CobaltFilePartition.Schema.ShreddedCobalt, !exists, flag);
				cobaltFilePartition.CobaltEndpoint.ExecuteRequest(request);
				if (request.HasSideEffects)
				{
					cobaltFilePartition.CommitChanges();
				}
			}
		}
		AddOptionalOutputAttributes(request, etagReturn, lockType, haveOnlyDemotionChanges);
	}

	private void AddOptionalOutputAttributes(Request request, string etagReturn, SPFile.SPLockType lockType, bool haveOnlyDemotionChanges)
	{
		try
		{
			if (request.CompletedSuccessfully && !string.IsNullOrEmpty(etagReturn))
			{
				PutChangesRequest putChangesRequest = request as PutChangesRequest;
				QueryChangesRequest queryChangesRequest = request as QueryChangesRequest;
				if ((putChangesRequest == null || putChangesRequest.Input.PutChangesType != PutChangesRequest.Type.Partial) && (queryChangesRequest == null || !queryChangesRequest.Output.IsPartialResult) && (queryChangesRequest != null || putChangesRequest != null))
				{
					request.WssCellRequestOption.Output.Etag = etagReturn;
				}
			}
		}
		catch (Exception)
		{
		}
		if (lockType != SPFile.SPLockType.None && request.CompletedSuccessfully)
		{
			LockType cobaltLockTypeFromSPLockType = GetCobaltLockTypeFromSPLockType(lockType);
			request.WssCellRequestOption.Output.LockType = cobaltLockTypeFromSPLockType.ToString();
		}
		request.WssCellRequestOption.Output.HaveOnlyDemotionChanges = haveOnlyDemotionChanges;
		if (request.WssCellRequestOption.Input.GetFileProps.HasValue && request.WssCellRequestOption.Input.GetFileProps.Value)
		{
			try
			{
				request.WssCellRequestOption.Output.CreateTime = m_spFile.TimeCreated;
				request.WssCellRequestOption.Output.LastModifiedTime = m_spFile.TimeLastModified;
				request.WssCellRequestOption.Output.ModifiedBy = m_spFile.ModifiedBy.Name;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(6940614u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Fetching ModfiedTime/User/TimeCreated threw error: {0}. ERROR HANDLED and IGNORED.", ex2.Message.ToString());
			}
		}
	}

	private void DoAllocateExtendedGuidRange(AllocateExtendedGuidRangeRequest allocateExtendedGuidRangeRequest, bool spfileExists, HostBlobStore spBackingStore, bool cellSchemaIsGenericFdaHint)
	{
		CobaltFilePartition cobaltFilePartition = new CobaltFilePartition(deferredAccess: false, m_disposalEscrow);
		IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartition, spBackingStore, null, CobaltFilePartition.Schema.ShreddedCobalt, !spfileExists, m_spFile.NewDocId, cellSchemaIsGenericFdaHint);
		Roundtrip roundtrip = cobaltFilePartition.CobaltEndpoint.CreateRoundtrip();
		roundtrip.CoreRoundtripOption.Input = allocateExtendedGuidRangeRequest.RequestBatch.CoreRoundtripOption.Input;
		AllocateExtendedGuidRangeRequest allocateExtendedGuidRangeRequest2 = roundtrip.AllocateExtendedGuidRange();
		allocateExtendedGuidRangeRequest2.Input = allocateExtendedGuidRangeRequest.Input;
		roundtrip.Execute();
		roundtrip.ThrowIfAnyError();
		cobaltFilePartition.CommitChanges();
		allocateExtendedGuidRangeRequest.Output = allocateExtendedGuidRangeRequest2.Output;
		allocateExtendedGuidRangeRequest.SetCompletedSuccessfully();
	}

	private void DoQueryExpectedAccess(QueryExpectedAccessRequest queryExpectedAccessRequest)
	{
		GetExpectedAccess(out var hrRead, out var hrWrite);
		queryExpectedAccessRequest.Output = new QueryExpectedAccessRequest.OutputType();
		queryExpectedAccessRequest.Output.ErrorExpectedOnRead = ((hrRead == 0) ? new Error(ErrorValue.Nil) : CobaltUtils.MapHResultToCobaltError(hrRead));
		queryExpectedAccessRequest.Output.ErrorExpectedOnWrite = ((hrWrite == 0) ? new Error(ErrorValue.Nil) : CobaltUtils.MapHResultToCobaltError(hrWrite));
		queryExpectedAccessRequest.SetCompletedSuccessfully();
	}

	private void DoPutChanges(Request request, bool spfileExists, ref string etagReturn, bool expectNoFileExists, ulong currentStreamLength, ref HostBlobStore spBackingStore, bool backingStoreIsTemporaryForNewFile, bool cellSchemaIsGenericFdaHint, string contentChangeUnit, string clientFileId, PutChangesRequest requestAsPut, IHostBlobStoreUpdateCallback updateCallback, string exclusiveLockId, SPFile.SPLockType lockType, uint timeoutInMinutes, DateTime? timeLastModified, bool shouldReturnDisambiguatedFileName, bool runSavePipeline, SPFileSaveBinaryParameters saveBinaryParams)
	{
		if (saveBinaryParams == null)
		{
			throw new ArgumentNullException("saveBinaryParams");
		}
		if (expectNoFileExists && string.IsNullOrEmpty(saveBinaryParams.ETagMatch) && spfileExists && requestAsPut != null && (requestAsPut.Input.PutChangesType == PutChangesRequest.Type.Single || currentStreamLength != 0))
		{
			ULS.SendTraceTag(6940616u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Etag coherency check enabled and ExpectNoFileExists is true, but file already present in the current location");
			if (shouldReturnDisambiguatedFileName)
			{
				ULS.SendTraceTag(6940617u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "shouldReturnDisambiguatedFileName flag is set. Retrieving a unique name from the folder");
				request.GenericRoundtripOption.Output.SuggestedFileName = m_spFile.ParentFolder.GetUniqueFilename(m_spFile.Name, " (", ")");
			}
			throw new ErrorException(new Error(ErrorValue.CoherencyFailure));
		}
		if (request is StreamFragmentUpdateRequest && m_spFile.LockType != SPFile.SPLockType.None)
		{
			throw new ErrorException(new Error(ErrorValue.FileAlreadyLockedOnServer));
		}
		object varProperties = null;
		bool flag = contentChangeUnit != null || clientFileId != null;
		if (flag)
		{
			ConvertSyncParamsToMetaInfo(ref varProperties, contentChangeUnit, clientFileId);
		}
		BlobAggregator mrtStore = null;
		SPFileStreamStore mrtHostStore = null;
		bool shouldUseNewMRTStore = false;
		if (requestAsPut == null || requestAsPut.Input.PutChangesType == PutChangesRequest.Type.Partial || requestAsPut.Input.PutChangesType == PutChangesRequest.Type.LastPartial)
		{
			GetMrtStore(request, contentChangeUnit, clientFileId, flag, ref varProperties, cellSchemaIsGenericFdaHint, spfileExists, out mrtHostStore, out mrtStore, out shouldUseNewMRTStore);
			if (shouldUseNewMRTStore && backingStoreIsTemporaryForNewFile)
			{
				UpgradeTelemetry upgradeTelemetry = null;
				spBackingStore = GetSpBackingStore(request, m_spFile != null, out updateCallback, ref etagReturn, ref currentStreamLength, ref upgradeTelemetry, out var _);
			}
		}
		bool forceChainOptimization = false;
		if (spfileExists)
		{
			TryThrottling(ref forceChainOptimization);
		}
		CobaltFilePartition cobaltFilePartition = null;
		DataHashingMetrics dataHashingMetrics = new DataHashingMetrics();
		StsHostMetadataStorePullCommit metadataStore = new StsHostMetadataStorePullCommit(m_spFile, saveBinaryParams);
		if ((requestAsPut != null && requestAsPut.Input.PutChangesType == PutChangesRequest.Type.Partial && shouldUseNewMRTStore) || (requestAsPut == null && !runSavePipeline))
		{
			cobaltFilePartition = new CobaltFilePartition(deferredAccess: false, m_disposalEscrow);
			if (currentStreamLength != 0)
			{
				cobaltFilePartition.PrimeCachedFileLength(currentStreamLength);
			}
			IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartition, spBackingStore, null, CobaltFilePartition.Schema.ShreddedCobalt, m_spFile == null, m_spFile.NewDocId, cellSchemaIsGenericFdaHint, cellSchemaIsGenericFdaHint ? BranchCacheInstance.CreateHashGenerationDelegate(m_disposalEscrow) : null, CobaltFilePartition.FileDataExclusion.NoExclusion, useWaterlineGuidForSerialNumberKnowledge: false, !SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash), dataHashingMetrics, metadataStore);
		}
		else
		{
			CobaltFilePartitionPullCommit cobaltFilePartitionPullCommit = new CobaltFilePartitionPullCommit(deferredAccess: false, m_disposalEscrow);
			if (currentStreamLength != 0)
			{
				cobaltFilePartitionPullCommit.PrimeCachedFileLength(currentStreamLength);
			}
			cobaltFilePartition = cobaltFilePartitionPullCommit;
			IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartitionPullCommit, spBackingStore, updateCallback, mrtStore, CobaltFilePartition.Schema.ShreddedCobalt, !spfileExists, m_spFile.NewDocId, cellSchemaIsGenericFdaHint, cellSchemaIsGenericFdaHint ? BranchCacheInstance.CreateHashGenerationDelegate(m_disposalEscrow) : null, CobaltFilePartition.FileDataExclusion.NoExclusion, requestAsPut != null && requestAsPut.Input.PutChangesType != PutChangesRequest.Type.Partial, requestAsPut != null && requestAsPut.Input.PutChangesType == PutChangesRequest.Type.Partial, !SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash), dataHashingMetrics, metadataStore);
		}
		Roundtrip roundtrip = cobaltFilePartition.CobaltEndpoint.CreateRoundtrip();
		roundtrip.CoreRoundtripOption.Input = request.RequestBatch.CoreRoundtripOption.Input;
		PutChangesRequest putChangesRequest = null;
		Request request2;
		if (requestAsPut != null)
		{
			putChangesRequest = roundtrip.PutChanges();
			putChangesRequest.RequestOptions.SetFromCopy(request.RequestOptions);
			if (forceChainOptimization)
			{
				putChangesRequest.RequestOptions.Option<DiagnosticRequestOption>().Input.ForceRevisionChainOptimization = true;
			}
			putChangesRequest.InputObject = request.InputObject;
			_ = requestAsPut.Input.ReturnDataElementsAdded;
			if (requestAsPut.Input.PutChangesType != PutChangesRequest.Type.Partial)
			{
				putChangesRequest.Input.ReturnDataElementsAdded = true;
			}
			roundtrip.CellRoundtripOption.Input.RequestDataElementCollection.AddDataElements(request.CellRoundtripOption.Input.RequestDataElementCollection);
			roundtrip.CellRoundtripOption.Input.ReservedExtendedGuidRangeUsed = request.CellRoundtripOption.Input.ReservedExtendedGuidRangeUsed;
			roundtrip.CellRoundtripOption.Input.TransferredExtendedGuidRangeGuidComponent = request.CellRoundtripOption.Input.TransferredExtendedGuidRangeGuidComponent;
			roundtrip.CellRoundtripOption.Input.TransferredExtendedGuidRangeIntegerRangeStart = request.CellRoundtripOption.Input.TransferredExtendedGuidRangeIntegerRangeStart;
			if (requestAsPut.Input.PutChangesType == PutChangesRequest.Type.LastPartial && (string)m_spFile.Properties["vti_ZeroByteFileIsOverwriteable"] == "true")
			{
				ConvertSyncParamsToMetaInfo(ref varProperties, contentChangeUnit, clientFileId, "false");
				putChangesRequest.Input.StorageIndexIdExpected = DataElementId.Nil;
				putChangesRequest.Input.ImplyNullExpectedIfNoMapping = false;
				WaterlineKnowledge.Builder builder = new WaterlineKnowledge.Builder();
				builder.SetWaterline(new ExtendedGuid(HashedGuid.Get(new Guid((from b in m_spFile.UniqueId.ToByteArray()
					select (byte)(b ^ 0xFF)).ToArray())), 1u), (ulong)m_spFile.NextBSN);
				builder.SetWaterline(new ExtendedGuid(HashedGuid.Get(new Guid((from b in m_spFile.UniqueId.ToByteArray()
					select (byte)(b ^ 0xFF)).ToArray())), 2u), (ulong)m_spFile.NextBSN);
				Knowledge.Builder builder2 = new Knowledge.Builder();
				builder2.AddContainedKnowledge(builder.FinishBuild());
				putChangesRequest.Input.ClientKnowledge = Knowledge.Merge(putChangesRequest.Input.ClientKnowledge, builder2.FinishBuild());
			}
			request2 = putChangesRequest;
		}
		else
		{
			request2 = roundtrip.CreateRequest(request.GetType());
			request2.RequestOptions.SetFromCopy(request.RequestOptions);
			request2.InputObject = request.InputObject;
		}
		CellRequestConciseLoggingMetrics metrics = request.GetMetrics<CellRequestConciseLoggingMetrics>();
		if (metrics != null)
		{
			request2.AddMetrics(metrics);
		}
		try
		{
			if (metrics != null)
			{
				metrics.OldFileSize = (spfileExists ? m_spFile.Length : 0);
				metrics.WasMultiSessionTransactionSupported = shouldUseNewMRTStore;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6940618u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Collecting metrics for logging threw error: {0}. ERROR HANDLED and IGNORED. Stack: {1}", ex.Message, ex.StackTrace);
		}
		using (new LogScope(Log.Tag.Host, Log.Level.Verbose, Log.LogFlags.LogElapsedTime, "Executing inner roundtrip"))
		{
			roundtrip.Execute();
		}
		if (request2.Error != null && mrtHostStore != null && request2.Error.ErrorValue == ErrorValue.MrtPartitionReachedQuota)
		{
			mrtHostStore.DeleteAllBlobs(allowThrow: false);
		}
		roundtrip.ThrowIfAnyError();
		if (cobaltFilePartition.CellSchemaId.HasValue && cobaltFilePartition.CellSchemaId.Value == CellStorageUsageConstants.OnenoteTocCellSchemaId)
		{
			try
			{
				OneNoteTocFile.BuildTocHeader(cobaltFilePartition.CobaltEndpoint, out var _);
			}
			catch (ErrorException ex2)
			{
				Log.Write(Log.Tag.Host, Log.Level.Error, "Cobalt error when trying to generate TOC header. Error: {0} Message: {1}", ex2.Error.ErrorValue, ex2.Error.Message);
			}
			catch (Exception ex3)
			{
				Log.Write(Log.Tag.Host, Log.Level.Error, "Non cobalt error when trying to generate TOC header. {0}", ex3.ToString());
			}
		}
		if (cobaltFilePartition.CellSchemaIsGenericFda.HasValue)
		{
			cellSchemaIsGenericFdaHint = cobaltFilePartition.CellSchemaIsGenericFda.Value;
		}
		bool flag2 = false;
		ulong maxBsnBeforeSavePipelineModifications = 0uL;
		Guid guid = (spfileExists ? new Guid((from b in m_spFile.UniqueId.ToByteArray()
			select (byte)(b ^ 0xFF)).ToArray()) : new Guid((from b in m_spFile.NewDocId.ToByteArray()
			select (byte)(b ^ 0xFF)).ToArray()));
		ExtendedGuid eguid = new ExtendedGuid(guid, 1u);
		ExtendedGuid eguid2 = new ExtendedGuid(guid, 2u);
		if (runSavePipeline || (requestAsPut != null && requestAsPut.Input.PutChangesType != PutChangesRequest.Type.Partial))
		{
			using (new LogScope(Log.Tag.Host, Log.Level.Verbose, Log.LogFlags.LogElapsedTime, "SendPutThroughSavePipeline"))
			{
				AvStatus avStatus = (spfileExists ? AvScan.VirusScanForRoundtripIfNeeded(m_spFile, roundtrip, cobaltFilePartition) : null);
				if (putChangesRequest != null && putChangesRequest.Output.ResultantKnowledge.GetContainedKnowledge<WaterlineKnowledge>().GetWaterline(eguid) >= spBackingStore.CurrentStoreBsn && putChangesRequest.Output.ResultantKnowledge.GetContainedKnowledge<WaterlineKnowledge>().GetWaterline(eguid2) >= spBackingStore.CurrentStoreBsn)
				{
					flag2 = true;
				}
				using (ComponentMonitor.Create(ComponentId.SavePipeline))
				{
					etagReturn = SendPutThroughSavePipeline(requestAsPut, flag, varProperties, cellSchemaIsGenericFdaHint, spfileExists, (CobaltFilePartitionPullCommit)cobaltFilePartition, request, mrtHostStore, exclusiveLockId, lockType, timeoutInMinutes, avStatus, out maxBsnBeforeSavePipelineModifications, timeLastModified, saveBinaryParams);
				}
			}
		}
		else if (shouldUseNewMRTStore)
		{
			cobaltFilePartition.CommitChanges();
		}
		if (requestAsPut != null && !requestAsPut.Input.ReturnDataElementsAdded)
		{
			putChangesRequest.Output.DataElementsAdd = CollectionAtom<DataElementId>.Empty;
		}
		request.OutputObject = request2.OutputObject;
		if (requestAsPut != null && requestAsPut.Input.PutChangesType == PutChangesRequest.Type.Partial && !cellSchemaIsGenericFdaHint && mrtStore != null)
		{
			Guid guid2 = GuidTransform.XorGuid(m_spFile.UniqueId, mrtStoreWaterlineSalt);
			WaterlineKnowledge.Builder builder3 = new WaterlineKnowledge.Builder();
			builder3.SetWaterline(new ExtendedGuid(guid2, 1u), mrtStore.CurrentStoreBsn);
			Knowledge.Builder builder4 = new Knowledge.Builder();
			builder4.AddContainedKnowledge(builder3.FinishBuild());
			requestAsPut.Output.ResultantKnowledge = Knowledge.Merge(requestAsPut.Output.ResultantKnowledge, builder4.FinishBuild());
		}
		if (requestAsPut != null)
		{
			requestAsPut.ResponseDataElementCollection.AddDataElements(putChangesRequest.ResponseDataElementCollection);
			if (m_spFile.Web.Site.WebApplication.Farm.ServerDebugFlags.Contains(9))
			{
				AddBsnTagToOpaqueKnowledge(requestAsPut, FilePartitionId.Content, m_spFile);
			}
			if (flag2)
			{
				WaterlineKnowledge.Builder builder5 = new WaterlineKnowledge.Builder();
				builder5.SetWaterline(eguid, maxBsnBeforeSavePipelineModifications);
				builder5.SetWaterline(eguid2, maxBsnBeforeSavePipelineModifications);
				Knowledge.Builder builder6 = new Knowledge.Builder();
				builder6.AddContainedKnowledge(builder5.FinishBuild());
				requestAsPut.Output.ResultantKnowledge = Knowledge.Merge(requestAsPut.Output.ResultantKnowledge, builder6.FinishBuild());
			}
			if (requestAsPut.Input.PutChangesType != PutChangesRequest.Type.Single)
			{
				PutTelemetry putTelemetry = PutTelemetry.CreateFromRequest(requestAsPut);
				if (metrics != null)
				{
					putTelemetry.ApplyOnMetrics(metrics);
				}
				putTelemetry.InjectNextTelemetryIntoResultantKnowledge(requestAsPut);
			}
		}
		request.SetCompletedSuccessfully();
		request.RequestOptions.SetFromCopy(request2.RequestOptions);
		if (metrics != null)
		{
			metrics.FileHashingBlobBytesRead += dataHashingMetrics.BlobBytesRead;
			metrics.FileHashingBlobsRead += dataHashingMetrics.BlobsRead;
			metrics.FileDataHashesComputed += dataHashingMetrics.DataHashesComputed;
			metrics.TimeSpentHashingFileInMilliseconds += dataHashingMetrics.TimeSpentHashingInMilliseconds;
		}
		HostBlobStoreMetrics hostBlobStore = cobaltFilePartition.GetMetrics().HostBlobStore;
		if (hostBlobStore != null)
		{
			HostBlobStoreMetrics metrics2 = request.GetMetrics<HostBlobStoreMetrics>();
			if (metrics2 == null)
			{
				request.AddMetrics(hostBlobStore);
			}
			else
			{
				metrics2.AddFrom(hostBlobStore);
			}
		}
	}

	private void TryThrottling(ref bool forceChainOptimization)
	{
		ErrorValue errorValue = (ErrorValue)(int)(m_spFile.Properties["vti_LastPutErrorValue"] ?? ((object)0));
		if (errorValue == ErrorValue.FileTooLarge)
		{
			forceChainOptimization = true;
		}
		int num = (int)(m_spFile.Properties["vti_PutErrorCount"] ?? ((object)0));
		long ticks = ((m_spFile.Properties["vti_LastFailedPutUtcTicks"] == null) ? 0 : ((DateTime)m_spFile.Properties["vti_LastFailedPutUtcTicks"]).Ticks);
		ULS.SendTraceTag(6940619u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Count of put errors: {0}.  Last error: {1} at {2}", num, errorValue, new DateTime(ticks));
		bool flag = false;
		int num2 = 0;
		if (num > 30)
		{
			if (DateTime.UtcNow.Subtract(new DateTime(ticks)).TotalMinutes <= 1440.0)
			{
				flag = true;
				num2 = 1440;
			}
		}
		else if (num > 15 && DateTime.UtcNow.Subtract(new DateTime(ticks)).TotalMinutes <= 60.0)
		{
			flag = true;
			num2 = 60;
		}
		if (flag)
		{
			Error error = new Error(ErrorValue.TooManyFailedPutAttempts, "Put throttled due to too many failed attempts. Allowing 1 per " + num2.ToString(CultureInfo.InvariantCulture) + " minutes.");
			error.ChainedError = new Error(errorValue);
			throw new ErrorException(error);
		}
	}

	private string SendPutThroughSavePipeline(PutChangesRequest requestAsPut, bool syncUpdate, object varProperties, bool cellSchemaIsGenericFdaHint, bool spfileExists, CobaltFilePartitionPullCommit cobaltFilePartition, Request request, SPFileStreamStore mrtHostStore, string exclusiveLockId, SPFile.SPLockType lockType, uint timeoutInMinutes, AvStatus avStatus, out ulong maxBsnBeforeSavePipelineModifications, DateTime? lastModifiedTime, SPFileSaveBinaryParameters saveBinaryParams)
	{
		if (saveBinaryParams == null)
		{
			throw new ArgumentNullException("saveBinaryParams");
		}
		Hashtable hashtable = SPUtility.HashtableFromArray(saveBinaryParams.Properties);
		if (!string.IsNullOrEmpty(saveBinaryParams.ETagMatch) && (!SPFile.CompareETags(m_spFile.ETag, saveBinaryParams.ETagMatch, out var equal) || !equal))
		{
			throw new ErrorException(ErrorValue.CoherencyFailure);
		}
		byte partition = m_spFile.FileFragmentManager.GetFileFragmentPartition(SPFileFragmentManager.s_Partition0.ToString("D")).privateToByte();
		SPFileStreamManager sPFileStreamManager = new SPFileStreamManager(partition, m_spFile.Web.Site.ContentDatabase.Id, request.CoreRoundtripOption.Input.RoundtripClientScenario);
		m_disposalEscrow.Add(sPFileStreamManager);
		CobaltStream cobaltStream = new CobaltStream(cobaltFilePartition, sPFileStreamManager.UserAgent);
		sPFileStreamManager.SetOutputCobaltStream(cobaltStream);
		string contentChangeUnit = request.WssCellRequestOption.Input.ContentChangeUnit;
		string clientFileId = request.WssCellRequestOption.Input.ClientFileId;
		Guid newDocId = (spfileExists ? Guid.Empty : m_spFile.NewDocId);
		bool flag = cobaltStream.PullCommitRequestedNewVersionCreation();
		if (!flag)
		{
			if (!cellSchemaIsGenericFdaHint)
			{
				if (!spfileExists)
				{
					flag = true;
				}
				else
				{
					int num = 10080;
					if (m_spFile.Web.Site.WebApplication.Farm.ServerDebugFlags.Contains(1011))
					{
						num = 1440;
					}
					flag = m_spFile.Properties["vti_TimeOfLastOneNoteVersionCreation"] == null || DateTime.UtcNow.Subtract((DateTime)m_spFile.Properties["vti_TimeOfLastOneNoteVersionCreation"]).TotalMinutes > (double)num;
				}
			}
			else if (spfileExists)
			{
				int num2 = 10;
				flag = m_spFile.Properties["vti_TimeOfLastCobaltVersionCreation"] == null || DateTime.UtcNow.Subtract((DateTime)m_spFile.Properties["vti_TimeOfLastCobaltVersionCreation"]).TotalMinutes > (double)num2;
			}
		}
		if (flag && !cellSchemaIsGenericFdaHint)
		{
			hashtable["vti_TimeOfLastOneNoteVersionCreation"] = DateTime.UtcNow;
		}
		else if (flag)
		{
			hashtable["vti_TimeOfLastCobaltVersionCreation"] = DateTime.UtcNow;
		}
		if (cellSchemaIsGenericFdaHint)
		{
			saveBinaryParams.IsBackgroundSave |= request.CoreRoundtripOption.Input.UserAgent.ClientBuildNumber >= new BuildNumber(15, 0, 0, 0) && request.CoreRoundtripOption.Input.RoundtripClientScenario.RequestSourceProp == RoundtripClientScenario.RequestSource.AutoGenerated && request.CoreRoundtripOption.Input.UserAgent.Platform == UserAgentPlatform.Known.Wac && request.CoreRoundtripOption.Input.UserAgent.Client == UserAgentClient.Known.PowerPoint;
		}
		else if (spfileExists)
		{
			saveBinaryParams.IsBackgroundSave |= !flag;
		}
		if (saveBinaryParams.LockIdMatch == null)
		{
			saveBinaryParams.LockIdMatch = ((requestAsPut != null && requestAsPut.Input.LockId.HasValue && string.IsNullOrEmpty(exclusiveLockId)) ? requestAsPut.Input.LockId.ToString() : null);
		}
		saveBinaryParams.BypassVirusScan |= !cellSchemaIsGenericFdaHint && !m_spFile.Web.Site.WebApplication.Farm.ServerDebugFlags.Contains(7);
		saveBinaryParams.FileStreamManager = sPFileStreamManager;
		saveBinaryParams.PartitionsToDelete = (SPFarm.CheckFlag(ServerDebugFlags.DisableNewMRTStore) ? new HashSet<string>(new string[1] { "74508fd7-9820-49b3-9c40-d4047c957104" }) : SPFileStreamStore.PartitionsToNukeOnSave);
		saveBinaryParams.CellStoragePartitionsToDelete = new List<string>();
		saveBinaryParams.CreateVersion |= flag;
		saveBinaryParams.SyncUpdate = syncUpdate;
		saveBinaryParams.NewLockId = exclusiveLockId;
		saveBinaryParams.NewLockType = lockType;
		saveBinaryParams.NewLockTimeout = new TimeSpan(0, (int)timeoutInMinutes, 0);
		saveBinaryParams.FailIfRequiredCheckout = !cellSchemaIsGenericFdaHint;
		saveBinaryParams.ThrowOnVirusFound = true;
		saveBinaryParams.NewDocId = newDocId;
		if (!cellSchemaIsGenericFdaHint)
		{
			saveBinaryParams.CheckRequiredFields = false;
		}
		if (spfileExists && (saveBinaryParams.IsBackgroundSave || saveBinaryParams.BypassVirusScan))
		{
			saveBinaryParams.NewVirusVendorId = m_spFile.VirusVendorId;
			saveBinaryParams.NewVirusStatus = m_spFile.VirusStatus;
			saveBinaryParams.NewVirusInfo = m_spFile.VirusInfo;
			if (!cellSchemaIsGenericFdaHint)
			{
				saveBinaryParams.NewVirusInfoEx = m_spFile.VirusInfoEx;
			}
		}
		if (avStatus != null && avStatus.HaveUpdate)
		{
			saveBinaryParams.NewVirusInfoEx = avStatus.PruneAndSerialize();
			saveBinaryParams.NewVirusVendorId = avStatus.CurrentSignature;
			saveBinaryParams.NewVirusStatus = avStatus.OverallStatus;
			saveBinaryParams.NewVirusInfo = avStatus.OverallMessage;
			if (avStatus.HaveNonODBUpdate)
			{
				hashtable[AvStatus.TimeOfLastOneNoteNonODBAVScanOnUpload] = DateTime.UtcNow;
			}
		}
		if (lastModifiedTime.HasValue)
		{
			saveBinaryParams.TimeLastModified = lastModifiedTime.Value;
			saveBinaryParams.UseTimeLastModified = true;
		}
		if (spfileExists && m_spFile.Properties.ContainsKey("vti_LastPutErrorValue"))
		{
			hashtable["vti_LastPutErrorValue"] = null;
			hashtable["vti_PutErrorCount"] = null;
			hashtable["vti_LastFailedPutUtcTicks"] = null;
		}
		if (hashtable.Count > 0)
		{
			ConvertSyncParamsToMetaInfo(ref varProperties, contentChangeUnit, clientFileId, "false", hashtable);
		}
		saveBinaryParams.Properties = varProperties;
		try
		{
			m_spFile.SaveBinary(null, saveBinaryParams);
		}
		catch (SPException ex)
		{
			if (spfileExists)
			{
				Error error = CobaltUtils.MapHResultToCobaltError(ex.ErrorCode, ex.Message);
				if (error.ErrorValue != ErrorValue.StoreBusyRetryLater && error.ErrorValue != ErrorValue.CoherencyFailure)
				{
					m_spFile.Properties["vti_LastPutErrorValue"] = (int)error.ErrorValue;
					m_spFile.Properties["vti_PutErrorCount"] = (int)(m_spFile.Properties["vti_PutErrorCount"] ?? ((object)0)) + 1;
					m_spFile.Properties["vti_LastFailedPutUtcTicks"] = DateTime.UtcNow;
				}
				if (avStatus != null && avStatus.HaveNonODBUpdate)
				{
					m_spFile.Properties[AvStatus.TimeOfLastOneNoteNonODBAVScanOnUpload] = DateTime.UtcNow;
				}
				try
				{
					m_spFile.UpdateInternal(migrationSemantics: false, reGhost: true, saveBinaryParams.LockIdMatch);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(6940620u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "UpdateInternal threw error: {0}. ERROR HANDLED and IGNORED. Stack: {1}", ex2.Message, ex2.StackTrace);
				}
			}
			throw;
		}
		finally
		{
			if (requestAsPut != null && requestAsPut.Input.PutChangesType == PutChangesRequest.Type.LastPartial)
			{
				mrtHostStore?.DeleteAllBlobs(allowThrow: false);
			}
		}
		maxBsnBeforeSavePipelineModifications = cobaltStream.MaxBsnBeforeAnyModification;
		try
		{
			CellRequestConciseLoggingMetrics metrics = request.GetMetrics<CellRequestConciseLoggingMetrics>();
			if (metrics != null)
			{
				metrics.NewFileSize = m_spFile.Length;
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(6940621u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Collecting metrics for logging threw error: {0}. ERROR HANDLED and IGNORED. Stack: {1}", ex3.Message, ex3.StackTrace);
		}
		return saveBinaryParams.OutETagNew;
	}

	private void GetMrtStore(Request request, string contentChangeUnit, string clientFileId, bool syncUpdate, ref object varProperties, bool cellSchemaIsGenericFdaHint, bool spfileExists, out SPFileStreamStore mrtHostStore, out BlobAggregator mrtStore, out bool shouldUseNewMRTStore)
	{
		if (!cellSchemaIsGenericFdaHint && !spfileExists && request.CoreRoundtripOption.Input.UserAgent.Client.KnownId == UserAgentClient.Known.Id.OneNote)
		{
			shouldUseNewMRTStore = false;
			Error error = new Error(ErrorValue.CoherencyFailure);
			error.ChainedError = new Error(ErrorValue.FileNotFound);
			throw new ErrorException(error);
		}
		if (!spfileExists)
		{
			using MemoryStream file = new MemoryStream(new byte[0]);
			ConvertSyncParamsToMetaInfo(ref varProperties, contentChangeUnit, clientFileId, "true");
			SPFileCollectionAddParameters sPFileCollectionAddParameters = new SPFileCollectionAddParameters();
			sPFileCollectionAddParameters.CheckRequiredFields = false;
			sPFileCollectionAddParameters.AutoCheckoutOnInvalidData = false;
			sPFileCollectionAddParameters.FailIfRequiredCheckout = !cellSchemaIsGenericFdaHint;
			sPFileCollectionAddParameters.SyncUpdate = syncUpdate;
			sPFileCollectionAddParameters.Overwrite = false;
			sPFileCollectionAddParameters.Properties = varProperties;
			m_spFile = m_spFile.Web.Files.Add(m_spFile.Url, file, sPFileCollectionAddParameters);
		}
		UserAgentClient client = request.RequestBatch.CoreRoundtripOption.Input.UserAgent.Client;
		if (SPFileStreamStore.ShouldUseNewMRTStore(m_spFile) && !(client == UserAgentClient.Known.OneNote) && !(client == UserAgentClient.Known.OneNoteService))
		{
			mrtHostStore = null;
			mrtStore = null;
			shouldUseNewMRTStore = true;
			return;
		}
		SPFileStreamManager sPFileStreamManager = new SPFileStreamManager(byte.MaxValue, m_spFile.Web.Site.ContentDatabase.Id);
		m_disposalEscrow.Add(sPFileStreamManager);
		shouldUseNewMRTStore = false;
		mrtHostStore = sPFileStreamManager.CreateStoreForDoc(m_spFile);
		mrtHostStore.SourceCellSchemaIsGenericFdaOverride = cellSchemaIsGenericFdaHint;
		mrtStore = new BlobAggregator(new SPFileStreamHostBlobStore(mrtHostStore, m_disposalEscrow));
		if (!(request is PutChangesRequest putChangesRequest))
		{
			return;
		}
		putChangesRequest.AddMetrics(mrtStore.TheBlobAggregatorMetrics.BackingStore);
		if (putChangesRequest.Input.PutChangesType != PutChangesRequest.Type.LastPartial)
		{
			return;
		}
		try
		{
			CellRequestConciseLoggingMetrics metrics = putChangesRequest.GetMetrics<CellRequestConciseLoggingMetrics>();
			if (metrics != null)
			{
				if (spfileExists)
				{
					metrics.OldFileSize = m_spFile.Length;
				}
				else
				{
					metrics.OldFileSize = 0L;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6940622u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Collecting metrics for logging threw error: {0}. ERROR HANDLED and IGNORED. Stack: {1}", ex.Message.ToString(), ex.StackTrace);
		}
	}

	private void DoQueryChanges(QueryChangesRequest requestAsQuery, bool spfileExists, ulong currentStreamLength, UpgradeTelemetry upgradeTelemetry, HostBlobStore spBackingStore, bool cellSchemaIsGenericFdaHint, string etagMatch, out bool haveOnlyDemotionChanges)
	{
		bool equal = false;
		string eTag = m_spFile.ETag;
		if (!string.IsNullOrEmpty(etagMatch) && (!SPFile.CompareETags(etagMatch, eTag, out equal) || !equal))
		{
			ULS.SendTraceTag(6940623u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "ETag client mismatch on download for {0}, {1) != {2}", m_spFile, eTag, etagMatch);
			throw new COMException("Client ETag mismatch", -2130575305);
		}
		bool wasFFD = false;
		CobaltFilePartition cobaltFilePartition = new CobaltFilePartition(deferredAccess: false, m_disposalEscrow);
		if (currentStreamLength != 0)
		{
			cobaltFilePartition.PrimeCachedFileLength(currentStreamLength);
		}
		IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartition, spBackingStore, null, CobaltFilePartition.Schema.ShreddedCobalt, !spfileExists, m_spFile.NewDocId, cellSchemaIsGenericFdaHint, null, CobaltFilePartition.FileDataExclusion.NoExclusion, useWaterlineGuidForSerialNumberKnowledge: false, !SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash));
		if (requestAsQuery.Input.Knowledge == null || requestAsQuery.Input.Knowledge.KnowsNothing)
		{
			requestAsQuery.Input.Knowledge = Knowledge.Empty;
			wasFFD = true;
		}
		AddUpgradeTelemetry(requestAsQuery, upgradeTelemetry);
		CellRequestConciseLoggingMetrics metrics = requestAsQuery.GetMetrics<CellRequestConciseLoggingMetrics>(ensureExist: true);
		QueryTelemetry queryTelemetry = new QueryTelemetry(requestAsQuery.Input.Knowledge);
		bool flag = true;
		try
		{
			if (metrics != null)
			{
				metrics.OldFileSize = (spfileExists ? m_spFile.Length : 0);
			}
			if (queryTelemetry.MrtId != 0 && metrics != null)
			{
				metrics.MrtId = queryTelemetry.MrtId;
			}
			ULS.SendTraceTag(6940624u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, queryTelemetry.ToString());
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6940625u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Collecting metrics for logging threw error: {0}. ERROR HANDLED and IGNORED. Stack: {1}", ex.Message.ToString(), ex.StackTrace);
		}
		if (queryTelemetry.BouncerAuthTime != 0)
		{
			ULS.SendTraceTag(6940626u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bouncer Authorized Request for MrtID {0}", queryTelemetry.MrtId);
		}
		string text = CobaltThrottlingUtils.SiteThrottlingKeyFromRequest(m_spFile);
		ulong num = CobaltThrottlingUtils.CalculatePrechargeValue(currentStreamLength, queryTelemetry, requestAsQuery.Input.DataElementQuotaInBytes);
		if (queryTelemetry.MrtId == 0)
		{
			metrics.ThrottlingReason = CobaltThrottlingUtils.ThrottleRequestBasedOnSiteAndGlobalResourceTracking(m_spFile, text, requestAsQuery, num, isPreCharge: true);
			if (metrics.ThrottlingReason != ThrotReason.None)
			{
				flag = false;
				num = 0uL;
				ULS.SendTraceTag(6940627u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Throttler: Request rejected for {0} for key {1} Scenario {2}", metrics.ThrottlingReason, text, requestAsQuery.RoundtripOptions.Option<CoreRoundtripOption>().Input.RoundtripClientScenario);
			}
		}
		else
		{
			CobaltThrottlingUtils.RegisterRequestResourceUsage(text, num, isPreCharge: true);
		}
		Roundtrip roundtrip = cobaltFilePartition.CobaltEndpoint.CreateRoundtrip();
		roundtrip.CellRoundtripOption.Input.HashingScheme = requestAsQuery.CellRoundtripOption.Input.HashingScheme;
		roundtrip.CellRoundtripOption.Input.RequestHashesInsteadOfData = requestAsQuery.CellRoundtripOption.Input.RequestHashesInsteadOfData;
		roundtrip.CellRoundtripOption.Input.ReturnDataElementHashes = requestAsQuery.CellRoundtripOption.Input.ReturnDataElementHashes;
		QueryChangesRequest queryChangesRequest = roundtrip.QueryChanges();
		queryChangesRequest.Input = requestAsQuery.Input;
		queryChangesRequest.AddMetrics(requestAsQuery.GetMetrics<CellRequestConciseLoggingMetrics>());
		if (flag)
		{
			roundtrip.Execute();
			roundtrip.ThrowIfAnyError();
		}
		else
		{
			queryChangesRequest.ForceSetCompletedWithError(new Error(ErrorValue.StoreBusyRetryLater));
		}
		haveOnlyDemotionChanges = queryChangesRequest.WssCellRequestOption.Output.HaveOnlyDemotionChanges.HasValue && queryChangesRequest.WssCellRequestOption.Output.HaveOnlyDemotionChanges.Value;
		HostBlobStoreMetrics hostBlobStore = cobaltFilePartition.GetMetrics().HostBlobStore;
		if (hostBlobStore != null)
		{
			requestAsQuery.AddMetrics(hostBlobStore);
		}
		ulong num2 = ((hostBlobStore != null) ? (hostBlobStore.ReadBlobBytes + hostBlobStore.ChangeQueriedBlobBytes) : 131072);
		ulong num3 = ((num < num2) ? (num2 - num) : 0);
		if (num3 != 0)
		{
			CobaltThrottlingUtils.RegisterRequestResourceUsage(text, num3, isPreCharge: false);
		}
		if (queryChangesRequest.CompletedSuccessfully)
		{
			StsBouncerState.CheckBouncer(m_spFile, requestAsQuery, queryTelemetry, metrics, queryChangesRequest, wasFFD, text, num, currentStreamLength);
		}
		requestAsQuery.Output = queryChangesRequest.Output;
		if (queryChangesRequest.CompletedSuccessfully)
		{
			AvScan.VirusScanForRoundtripIfNeeded(m_spFile, roundtrip, cobaltFilePartition);
			requestAsQuery.Output.LearnedKnowledge = Knowledge.Merge(requestAsQuery.Input.Knowledge, requestAsQuery.Output.LearnedKnowledge);
			requestAsQuery.ResponseDataElementCollection.AddDataElements(roundtrip.ResponseDataElementCollection);
			if ((queryChangesRequest.Input.TheFilter == null || queryChangesRequest.Input.IncludeFilteredOutInKnowledge) && !queryChangesRequest.Output.IsPartialResult)
			{
				AddBsnTagToOpaqueKnowledge(requestAsQuery, FilePartitionId.Content, m_spFile);
			}
			ULS.SendTraceTag(6940628u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Knowledge Before Telemetry Injection {0}", requestAsQuery.Output.LearnedKnowledge);
			queryTelemetry.InjectIntoOutputLearnedKnowledge(requestAsQuery);
			Knowledge knowledge = ((m_spFile.StreamSchema.GetHostBlobStoreSchema() == HostBlobStoreSchema.RtmTagging) ? UpgradeTelemetry.VersionKnowledgePostBlobStoreUpgrade : UpgradeTelemetry.VersionKnowledgePostFileSchemaUpgrade);
			requestAsQuery.Output.LearnedKnowledge = Knowledge.Merge(requestAsQuery.Output.LearnedKnowledge, knowledge);
			if (requestAsQuery.Input.ReturnFileHash && !SPFarm.CheckFlag(ServerDebugFlags.DisableXorHash))
			{
				bool success;
				byte[] fileHash = cobaltFilePartition.GetFileHash(out success);
				if (success)
				{
					requestAsQuery.Output.FileHash = new FileHash(FileHash.HashType.AggregatedXorHash, fileHash);
				}
			}
			ULS.SendTraceTag(6940629u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Knowledge After Telemetry Injection {0}", requestAsQuery.Output.LearnedKnowledge);
			requestAsQuery.SetCompletedSuccessfully();
		}
		else
		{
			requestAsQuery.SetCompletedWithError(queryChangesRequest.Error);
		}
	}

	private HostBlobStore GetSpBackingStore(Request request, bool spfileExists, out IHostBlobStoreUpdateCallback updateCallback, ref string etagReturn, ref ulong currentStreamLength, ref UpgradeTelemetry upgradeTelemetry, out bool backingStoreIsTemporaryForNewFile)
	{
		HostBlobStore hostBlobStore;
		if (spfileExists)
		{
			int versionId = 0;
			if (request is QueryChangesRequest queryChangesRequest && queryChangesRequest.Input.Version != null)
			{
				MajorMinorVersionToken majorMinorVersionToken = queryChangesRequest.Input.Version as MajorMinorVersionToken;
				if (majorMinorVersionToken == null)
				{
					throw new ErrorException(ErrorValue.VersionNotFound);
				}
				versionId = (int)majorMinorVersionToken.Major * SPFile.MAX_MINORVERSION + (int)majorMinorVersionToken.Minor;
			}
			GetContentPartitionBackingStore(versionId, out hostBlobStore, out updateCallback, out etagReturn, out currentStreamLength);
			if (updateCallback != null)
			{
				if (!(request is QueryDiagnosticStorageDumpRequest) && request.RequestCategory != RequestCategory.Stream)
				{
					UpgradeIfNeeded(ref hostBlobStore, ref updateCallback, ref etagReturn, ref currentStreamLength, out upgradeTelemetry);
				}
				CellRequestConciseLoggingMetrics metrics = request.GetMetrics<CellRequestConciseLoggingMetrics>();
				if (upgradeTelemetry != null && metrics != null)
				{
					metrics.UpgradeSucceeded = upgradeTelemetry.UpgradeSucceeded;
					metrics.UpgradeDurationInMilliseconds = upgradeTelemetry.UpgradeDurationInMilliseconds;
				}
			}
			backingStoreIsTemporaryForNewFile = false;
		}
		else
		{
			TemporaryHostBlobStore.Config config = new TemporaryHostBlobStore.Config();
			config.TargetBlobSize = (ulong)IntegrationUtils.GetTargetBlobSize();
			TemporaryHostBlobStore.Config config2 = config;
			hostBlobStore = new TemporaryHostBlobStore(config2, m_disposalEscrow, "Temporary Store for New File", 12582912L);
			updateCallback = new TemporaryHostBlobStore.TemporaryHostBlobStoreUpdateCallback(hostBlobStore.CreateUpdate());
			backingStoreIsTemporaryForNewFile = true;
		}
		return MonitoredHostBlobStore.Create(hostBlobStore);
	}

	private static void OnFailedStoreOperation(SPFile spFile, ErrorException e)
	{
		if (e.Error.ErrorValue == ErrorValue.CoherencyFailure || e.Error.ErrorValue == ErrorValue.StoreBusyRetryLater)
		{
			spFile.Dirty();
			return;
		}
		throw e;
	}

	private static bool TryShortcutQueryChangesNoChanges(QueryChangesRequest requestAsQuery, FilePartitionId partitionId, SPFile spFile)
	{
		if (requestAsQuery == null || !TryGetBsnTagFromOpaqueKnowledge(requestAsQuery, out var bsnTag) || spFile.Web.Site.WebApplication.Farm.ServerDebugFlags.Contains(8))
		{
			return false;
		}
		byte partition = spFile.FileFragmentManager.GetFileFragmentPartition(partitionId.GuidId.ToString("D")).privateToByte();
		string bSNTagForPartition = spFile.GetBSNTagForPartition(partition);
		if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose))
		{
			ULS.SendTraceTag(6940630u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bsn Opaque Knowledge detected in query. [PartitionId: {0}]KnowledgeTag: {1}][StoreTag: {2}]", partitionId, bsnTag, bSNTagForPartition);
		}
		if (SPFile.CompareBSNTags(partition, bsnTag, bSNTagForPartition, out var incrementallyDifferent))
		{
			QueryTelemetry queryTelemetry = new QueryTelemetry(requestAsQuery.Input.Knowledge);
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(6940631u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "{0} for partition {1} in ShortcutQueryChanges with bsnTagMatch", queryTelemetry, partitionId);
			}
			if (queryTelemetry.IsTightLoopingClient(requestAsQuery.CoreRoundtripOption.Input.TestOption))
			{
				return false;
			}
			queryTelemetry.UpdateTelemetry(requestAsQuery.CoreRoundtripOption.Input.TestOption);
			requestAsQuery.NoChanges();
			queryTelemetry.InjectIntoOutputLearnedKnowledge(requestAsQuery);
			requestAsQuery.SetCompletedSuccessfully();
			if (ULS.ShouldTrace(ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose))
			{
				ULS.SendTraceTag(6940632u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Bsn Opaque Knowledge detected in query, short circuiting request. [PartitionId: {0}]", partitionId);
			}
			return true;
		}
		if (!incrementallyDifferent)
		{
			ULS.SendTraceTag(6940633u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Medium, "Non incremental bsn tags detected, throwing bad knowledge. StoreBsn:{0} FileBsn:{1}", bSNTagForPartition, bsnTag);
			throw new ErrorException(new Error(ErrorValue.BadKnowledge));
		}
		return false;
	}

	private static void AddBsnTagToOpaqueKnowledge(Request request, FilePartitionId partitionId, SPFile spFile)
	{
		ULS.SendTraceTag(6940634u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Adding bsn to Opaque Knowledge for request {0} in partition {1}", request.ToString(), partitionId);
		byte partition = spFile.FileFragmentManager.GetFileFragmentPartition(partitionId.GuidId.ToString("D")).privateToByte();
		string bSNTagForPartition = spFile.GetBSNTagForPartition(partition);
		AtomBuilder atomBuilder = new AtomBuilder();
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		byte[] bytes = uTF8Encoding.GetBytes(bSNTagForPartition);
		atomBuilder.Write(bytes, 0, bytes.Length);
		Atom data = atomBuilder.FinishBuild();
		Knowledge.Builder builder = new Knowledge.Builder();
		OpaqueKnowledge.Builder builder2 = new OpaqueKnowledge.Builder();
		builder2.SetData(SPStaticGuids.BsnOpaqueKnowledgeGuid, data);
		builder.AddContainedKnowledge(builder2.FinishBuild());
		PutChangesRequest putChangesRequest = request as PutChangesRequest;
		QueryChangesRequest queryChangesRequest = request as QueryChangesRequest;
		if (putChangesRequest != null)
		{
			putChangesRequest.Output.ResultantKnowledge = Knowledge.Merge(putChangesRequest.Output.ResultantKnowledge, builder.FinishBuild());
		}
		else if (queryChangesRequest != null)
		{
			queryChangesRequest.Output.LearnedKnowledge = Knowledge.Merge(queryChangesRequest.Output.LearnedKnowledge, builder.FinishBuild());
		}
	}

	private static bool TryGetBsnTagFromOpaqueKnowledge(QueryChangesRequest request, out string bsnTag)
	{
		bsnTag = null;
		if (request.Input.Knowledge == null)
		{
			return false;
		}
		OpaqueKnowledge containedKnowledge = request.Input.Knowledge.GetContainedKnowledge<OpaqueKnowledge>();
		if (containedKnowledge == null)
		{
			return false;
		}
		Atom data = containedKnowledge.GetData(SPStaticGuids.BsnOpaqueKnowledgeGuid);
		if (data == null)
		{
			return false;
		}
		byte[] array = new byte[data.Length];
		data.ReadIfPossible(0L, array, 0, (int)data.Length);
		UTF8Encoding uTF8Encoding = new UTF8Encoding();
		bsnTag = uTF8Encoding.GetString(array);
		return true;
	}

	private void GetExpectedAccess(out uint hrRead, out uint hrWrite)
	{
		using (new SPMonitoredScope("Cobalt: Managed Head GetExpectedAccess", 120000u, new SPSqlQueryCounter()))
		{
			hrRead = 0u;
			hrWrite = 0u;
			try
			{
				SPBasePermissions sPBasePermissions = SPBasePermissions.ViewListItems | SPBasePermissions.Open;
				SPBasePermissions sPBasePermissions2 = sPBasePermissions | SPBasePermissions.EditListItems;
				if (!m_spFile.Exists)
				{
					throw new ErrorException(ErrorValue.FileNotFound);
				}
				if ((m_spFile.EffectiveRawPermissions & sPBasePermissions) != sPBasePermissions)
				{
					hrRead = SPWin32ErrorHelper.HresultFromWin32(5u);
				}
				if ((m_spFile.EffectiveRawPermissions & sPBasePermissions2) != sPBasePermissions2 || m_spFile.ListItemAllFields.Fields.Cast<SPField>().Any((SPField field) => field.EnforceUniqueValues))
				{
					hrWrite = SPWin32ErrorHelper.HresultFromWin32(5u);
				}
				if (hrWrite != 0 || !IsOneNoteFileType(m_spFile.Name))
				{
					return;
				}
				try
				{
					bool flag = !m_spFile.RequiresCheckout;
					if (flag)
					{
						SPFieldCollection sPFieldCollection = null;
						SPContentType contentType = m_spFile.Item.ContentType;
						if (contentType != null)
						{
							sPFieldCollection = contentType.Fields;
						}
						else
						{
							SPDocumentLibrary documentLibrary = m_spFile.DocumentLibrary;
							if (documentLibrary != null)
							{
								sPFieldCollection = documentLibrary.Fields;
							}
						}
						if (sPFieldCollection != null)
						{
							foreach (SPField item in sPFieldCollection)
							{
								if ((item.Required || item.ValidationFormula != null) && m_spFile.Item[item.InternalName] == null)
								{
									ULS.SendTraceTag(6940637u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Verbose, "Column {0} is either Required = {1} or have validation formula '{2}'", item.Title, item.Required, item.ValidationFormula);
									flag = false;
									break;
								}
							}
						}
					}
					if (!flag)
					{
						hrWrite = SPWin32ErrorHelper.HresultFromWin32(158u);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6940638u, ULSCat.msoulscat_Csi_General, ULSTraceLevel.Medium, "An exception was thrown while checking required properties and property validation.{0}", ex);
				}
			}
			catch (UnauthorizedAccessException e)
			{
				hrRead = hrResultFromException(e);
				hrWrite = hrRead;
			}
		}
	}

	private static uint hrResultFromException(Exception e)
	{
		if (e == null)
		{
			return 2147500037u;
		}
		if (e is DirectoryNotFoundException || e is FileNotFoundException)
		{
			return 2147942402u;
		}
		if (e is SPException ex)
		{
			return (uint)ex.ErrorCode;
		}
		if (e is COMException ex2)
		{
			return (uint)ex2.ErrorCode;
		}
		return (uint)Marshal.GetHRForException(e);
	}

	private void GetContentPartitionBackingStore(int versionId, out HostBlobStore hostBlobStore, out IHostBlobStoreUpdateCallback updateCallback, out string etagReturn, out ulong currentStreamLength)
	{
		etagReturn = string.Empty;
		hostBlobStore = null;
		bool flag = true;
		SPFileStreamManager sPFileStreamManager = new SPFileStreamManager(0, m_spFile.Web.Site.ContentDatabase.Id);
		m_disposalEscrow.Add(sPFileStreamManager);
		bool skipAV = !m_spFile.StreamSchema.GetCellSchemaIsGenericFda() && !m_spFile.Web.Site.WebApplication.Farm.ServerDebugFlags.Contains(7);
		if (versionId > 0)
		{
			SPFileVersion versionFromID = m_spFile.Versions.GetVersionFromID(versionId);
			if (versionFromID == null)
			{
				throw new ErrorException(ErrorValue.FileNotFound);
			}
			hostBlobStore = new SPFileStreamHostBlobStore(sPFileStreamManager.CreateStoreForDocVersion(versionFromID), m_disposalEscrow);
			currentStreamLength = (ulong)versionFromID.Length;
			flag = false;
		}
		else
		{
			hostBlobStore = GetCurrentContentPartitionBackingStore(sPFileStreamManager, skipAV, out etagReturn);
			currentStreamLength = (ulong)sPFileStreamManager.GetStoreFromInputLockBytes().OldStreamLength;
		}
		updateCallback = (flag ? (hostBlobStore as IHostBlobStoreUpdateCallback) : null);
	}

	private HostBlobStore GetCurrentContentPartitionBackingStore(SPFileStreamManager spFsm, bool skipAV, out string etagReturn)
	{
		SPOpenBinaryOptions openOptions = SPOpenBinaryOptions.None;
		if (skipAV)
		{
			openOptions = (SPOpenBinaryOptions)260;
		}
		m_spFile.OpenBinaryStream(openOptions, null, spFsm, out etagReturn, out var _);
		m_disposalEscrow.Add(new DisposableLockBytes(spFsm.GetInputLockBytes()));
		return new SPFileStreamHostBlobStore(spFsm.GetStoreFromInputLockBytes(), m_disposalEscrow);
	}

	internal void ProcessCellRequestToAlternatePartition(Request request, FilePartitionId partitionId, bool newFile)
	{
		if (!m_spFile.Exists)
		{
			throw new SPException("File not found", (int)SPWin32ErrorHelper.HresultFromWin32(2u));
		}
		QueryChangesRequest queryChangesRequest = request as QueryChangesRequest;
		if (TryShortcutQueryChangesNoChanges(queryChangesRequest, partitionId, m_spFile))
		{
			return;
		}
		byte partition = m_spFile.FileFragmentManager.GetFileFragmentPartition(partitionId.GuidId.ToString("D")).privateToByte();
		SPFileStreamManager sPFileStreamManager = new SPFileStreamManager(partition, m_spFile.Web.Site.ContentDatabase.Id);
		m_disposalEscrow.Add(sPFileStreamManager);
		SPFileStreamStore spFileStreamStore = sPFileStreamManager.CreateStoreForDoc(m_spFile);
		SPFileStreamHostBlobStore hostBlobStore = new SPFileStreamHostBlobStore(spFileStreamStore, m_disposalEscrow);
		CobaltFilePartition cobaltFilePartition = new CobaltFilePartition(deferredAccess: false, m_disposalEscrow);
		IntegrationUtils.ConfigureCobaltFilePartition(cobaltFilePartition, hostBlobStore, null, CobaltFilePartition.Schema.ShreddedCobalt, newFile, m_spFile.NewDocId, null, null, CobaltFilePartition.FileDataExclusion.NoExclusion, useWaterlineGuidForSerialNumberKnowledge: true);
		Roundtrip roundtrip = cobaltFilePartition.CobaltEndpoint.CreateRoundtrip();
		HostBlobStoreMetrics hostBlobStore2 = cobaltFilePartition.GetMetrics().HostBlobStore;
		if (hostBlobStore2 != null)
		{
			request.AddMetrics(hostBlobStore2);
		}
		if (queryChangesRequest != null)
		{
			QueryChangesRequest queryChangesRequest2 = roundtrip.QueryChanges();
			CellRequestConciseLoggingMetrics metrics = queryChangesRequest.GetMetrics<CellRequestConciseLoggingMetrics>();
			QueryTelemetry queryTelemetry = new QueryTelemetry(queryChangesRequest.Input.Knowledge);
			ULS.SendTraceTag(6940640u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "{0} for partition {1}", queryTelemetry, partitionId);
			if (queryTelemetry.IsTightLoopingClient(request.CoreRoundtripOption.Input.TestOption))
			{
				queryChangesRequest.ForceSetCompletedWithError(new Error(ErrorValue.BadKnowledge));
				if (metrics != null)
				{
					metrics.ThrottlingReason = ThrotReason.TLoop;
				}
				ULS.SendTraceTag(6940641u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Tight Loop Client detected against alternate parition, failing request with BadKnowledge Error");
				return;
			}
			queryChangesRequest2.Input = queryChangesRequest.Input;
			queryChangesRequest2.AddMetrics(queryChangesRequest.GetMetrics<CellRequestConciseLoggingMetrics>());
			roundtrip.Execute();
			roundtrip.ThrowIfAnyError();
			queryTelemetry.UpdateTelemetry(queryChangesRequest.CoreRoundtripOption.Input.TestOption);
			queryChangesRequest.Output = queryChangesRequest2.Output;
			if (queryChangesRequest2.CompletedSuccessfully)
			{
				request.ResponseDataElementCollection.AddDataElements(roundtrip.ResponseDataElementCollection);
				if ((queryChangesRequest2.Input.TheFilter == null || queryChangesRequest2.Input.IncludeFilteredOutInKnowledge) && !queryChangesRequest2.Output.IsPartialResult)
				{
					AddBsnTagToOpaqueKnowledge(queryChangesRequest, partitionId, m_spFile);
				}
				queryTelemetry.InjectIntoOutputLearnedKnowledge(queryChangesRequest);
				queryChangesRequest.SetCompletedSuccessfully();
			}
			else
			{
				queryChangesRequest.SetCompletedWithError(queryChangesRequest2.Error);
			}
		}
		else if (request is PutChangesRequest putChangesRequest)
		{
			PutChangesRequest putChangesRequest2 = roundtrip.PutChanges();
			putChangesRequest2.Input = putChangesRequest.Input;
			putChangesRequest2.AddMetrics(putChangesRequest.GetMetrics<CellRequestConciseLoggingMetrics>());
			roundtrip.CellRoundtripOption.Input.RequestDataElementCollection.AddDataElements(request.RequestDataElementCollection);
			roundtrip.Execute();
			roundtrip.ThrowIfAnyError();
			cobaltFilePartition.CommitChanges();
			putChangesRequest.Output = putChangesRequest2.Output;
			putChangesRequest.ResponseDataElementCollection.AddDataElements(putChangesRequest2.ResponseDataElementCollection);
			if (m_spFile.Web.Site.WebApplication.Farm.ServerDebugFlags.Contains(9))
			{
				AddBsnTagToOpaqueKnowledge(putChangesRequest, partitionId, m_spFile);
			}
			putChangesRequest.SetCompletedSuccessfully();
		}
		else if (request is QueryTotalDataElementSizeRequest queryTotalDataElementSizeRequest)
		{
			QueryTotalDataElementSizeRequest queryTotalDataElementSizeRequest2 = roundtrip.QueryTotalDataElementSize();
			queryTotalDataElementSizeRequest2.Input = queryTotalDataElementSizeRequest.Input;
			queryTotalDataElementSizeRequest2.AddMetrics(queryTotalDataElementSizeRequest.GetMetrics<CellRequestConciseLoggingMetrics>());
			roundtrip.Execute();
			roundtrip.ThrowIfAnyError();
			queryTotalDataElementSizeRequest.Output = queryTotalDataElementSizeRequest2.Output;
			queryTotalDataElementSizeRequest.ResponseDataElementCollection.AddDataElements(queryTotalDataElementSizeRequest2.ResponseDataElementCollection);
			queryTotalDataElementSizeRequest.SetCompletedSuccessfully();
		}
	}

	public static void ProcessEditorsTableCellRequest(Request request, SPFile spFile)
	{
		if (!spFile.Exists)
		{
			throw new SPException("File not found", (int)SPWin32ErrorHelper.HresultFromWin32(2u));
		}
		QueryChangesRequest queryChangesRequest = request as QueryChangesRequest;
		PutChangesRequest putChangesRequest = request as PutChangesRequest;
		if (TryShortcutQueryChangesNoChanges(queryChangesRequest, FilePartitionId.O14EditorsTable, spFile))
		{
			return;
		}
		if (queryChangesRequest != null)
		{
			QueryTelemetry queryTelemetry = new QueryTelemetry(queryChangesRequest.Input.Knowledge);
			ULS.SendTraceTag(6940643u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "{0} for Editors Table", queryTelemetry);
			if (!queryTelemetry.IsTightLoopingClient(request.CoreRoundtripOption.Input.TestOption))
			{
				using (DisposalEscrow disposalEscrow = new DisposalEscrow("Temporary Cell Storage"))
				{
					CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition = new CobaltTransientDataBlobPartition<EditorsTableBlob>(spFile, disposalEscrow);
					int num = 0;
					EditorsTableBlob editorsTableBlob = null;
					while (num < StsCoauthRequestProcessor.c_nRetryBlobLimit)
					{
						num++;
						try
						{
							editorsTableBlob = cobaltTransientDataBlobPartition.GetCobaltBlob(fCreateIfNotExists: false);
							if (editorsTableBlob != null)
							{
								editorsTableBlob.RoundtripId = request.GenericRoundtripOption.Input.CorrelationId;
							}
						}
						catch (ErrorException e)
						{
							if (num == StsCoauthRequestProcessor.c_nRetryBlobLimit)
							{
								throw;
							}
							OnFailedStoreOperation(spFile, e);
							continue;
						}
						break;
					}
					Knowledge knowledge = queryChangesRequest.Input.Knowledge;
					ulong num2 = editorsTableBlob?.Waterline ?? 0;
					ulong value = 0uL;
					knowledge?.GetContainedKnowledge<WaterlineKnowledge>().Waterlines.TryGetValue(StaticGuids.EditorsTableWaterlineExtendedGuid, out value);
					ULS.SendTraceTag(6940674u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "EditorsTable WL: Client {0} Server {1}", value, num2);
					if (value == 0 || num2 != value)
					{
						queryChangesRequest.Output = new QueryChangesRequest.OutputType();
						EditorsTableUtils.WriteEditorsTableToDataElementCollection((editorsTableBlob != null) ? new EditorsTable(editorsTableBlob.EditorsTableAsDictionary) : null, queryChangesRequest.ResponseDataElementCollection, out queryChangesRequest.Output.StorageIndexId);
						Knowledge.Builder builder = new Knowledge.Builder();
						WaterlineKnowledge.Builder builder2 = new WaterlineKnowledge.Builder();
						builder2.SetWaterline(StaticGuids.EditorsTableWaterlineExtendedGuid, num2);
						builder.AddContainedKnowledge(builder2.FinishBuild());
						queryChangesRequest.Output.LearnedKnowledge = builder.FinishBuild();
					}
					else
					{
						queryChangesRequest.NoChanges();
					}
					AddBsnTagToOpaqueKnowledge(queryChangesRequest, FilePartitionId.O14EditorsTable, spFile);
					queryTelemetry.UpdateTelemetry(queryChangesRequest.CoreRoundtripOption.Input.TestOption);
					queryTelemetry.InjectIntoOutputLearnedKnowledge(queryChangesRequest);
					queryChangesRequest.SetCompletedSuccessfully();
					return;
				}
			}
			queryChangesRequest.ForceSetCompletedWithError(new Error(ErrorValue.BadKnowledge));
			queryChangesRequest.GetMetrics<CellRequestConciseLoggingMetrics>().ThrottlingReason = ThrotReason.TLoop;
			ULS.SendTraceTag(6940672u, ULSCat.msoulscat_WSS_Cobalt, ULSTraceLevel.Verbose, "Tight Loop Client detected against Editors table, failing request with BadKnowledge Error");
		}
		else
		{
			if (putChangesRequest == null)
			{
				return;
			}
			using (DisposalEscrow disposalEscrow2 = new DisposalEscrow("Temporary Cell Storage"))
			{
				CobaltTransientDataBlobPartition<EditorsTableBlob> cobaltTransientDataBlobPartition2 = new CobaltTransientDataBlobPartition<EditorsTableBlob>(spFile, disposalEscrow2);
				EditorsTableBlob editorsTableBlob2 = null;
				int num3 = 0;
				while (num3 < StsCoauthRequestProcessor.c_nRetryBlobLimit)
				{
					num3++;
					try
					{
						editorsTableBlob2 = cobaltTransientDataBlobPartition2.GetCobaltBlob(fCreateIfNotExists: true);
						editorsTableBlob2.RoundtripId = request.GenericRoundtripOption.Input.CorrelationId;
					}
					catch (ErrorException e2)
					{
						OnFailedStoreOperation(spFile, e2);
						continue;
					}
					EditorsTable clientTable = EditorsTableUtils.DeserializeEditorsTableFromDataElementCollection(putChangesRequest.RequestDataElementCollection, putChangesRequest.Input.StorageIndexId);
					Guid clientIdOfUpdatedEditor;
					switch (EditorsTableUtils.InterpretIntendedEditorsTableAction(clientTable, new EditorsTable(editorsTableBlob2.EditorsTableAsDictionary), out clientIdOfUpdatedEditor))
					{
					case EditorsTableUtils.EditorsTableAction.AddOrRefreshMyself:
						editorsTableBlob2.AddClient(clientIdOfUpdatedEditor, spFile, hasEditPermission: true, 3600u);
						break;
					case EditorsTableUtils.EditorsTableAction.RemoveMyself:
						editorsTableBlob2.RemoveClient(clientIdOfUpdatedEditor, spFile);
						break;
					default:
						throw new ErrorException(new Error(ErrorValue.CoherencyFailure));
					}
					try
					{
						cobaltTransientDataBlobPartition2.WriteCobaltBlob(editorsTableBlob2);
					}
					catch (ErrorException e3)
					{
						OnFailedStoreOperation(spFile, e3);
						continue;
					}
					putChangesRequest.Output = new PutChangesRequest.OutputType
					{
						ResultantKnowledge = null
					};
					if (spFile.Web.Site.WebApplication.Farm.ServerDebugFlags.Contains(9))
					{
						AddBsnTagToOpaqueKnowledge(putChangesRequest, FilePartitionId.O14EditorsTable, spFile);
					}
					putChangesRequest.SetCompletedSuccessfully();
					return;
				}
			}
			throw new ErrorException(new Error(ErrorValue.StoreBusyRetryLater));
		}
	}

	private static void ConvertSyncParamsToMetaInfo(ref object varProperties, string contentChangeUnit, string clientFileID, string isZeroByteFileOverwriteable = null, Hashtable additionalProperties = null)
	{
		Hashtable hashtable = new Hashtable();
		if (contentChangeUnit != null)
		{
			hashtable.Add("vti_contentchangeunit", contentChangeUnit);
		}
		else
		{
			hashtable.Add("vti_contentchangeunit", string.Empty);
		}
		if (!string.IsNullOrEmpty(clientFileID))
		{
			hashtable.Add("vti_clientid", clientFileID);
		}
		if (!string.IsNullOrEmpty(isZeroByteFileOverwriteable))
		{
			hashtable.Add("vti_ZeroByteFileIsOverwriteable", isZeroByteFileOverwriteable);
		}
		if (additionalProperties != null)
		{
			foreach (object key in additionalProperties.Keys)
			{
				hashtable.Add(key, additionalProperties[key]);
			}
		}
		SPUtility.UpdateArrayFromHashtable(ref varProperties, hashtable);
	}

	public static bool IsOneNoteFileType(string path)
	{
		string extension = Path.GetExtension(path);
		if (extension == null)
		{
			return false;
		}
		extension = extension.ToUpperInvariant();
		if (!(extension == ".ONE") && !(extension == ".ONETMP"))
		{
			return extension == ".ONETOC2";
		}
		return true;
	}

	public static bool IsOneNoteToc(string path)
	{
		string extension = Path.GetExtension(path);
		if (extension == null)
		{
			return false;
		}
		extension = extension.ToUpperInvariant();
		return extension == ".ONETOC2";
	}

	public static LockType GetCobaltLockTypeFromSPLockType(SPFile.SPLockType spLockType)
	{
		return spLockType switch
		{
			SPFile.SPLockType.Exclusive => LockType.ExclusiveLock, 
			SPFile.SPLockType.Shared => LockType.SchemaLock, 
			_ => LockType.None, 
		};
	}
}
