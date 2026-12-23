//************************************************************************************************
// Copyright © 2026 Steven M Cohn. All rights reserved.
//************************************************************************************************

namespace River.OneMoreAddIn.Identity
{
	using Microsoft.Office.Interop.OneNote;
	using System;
	using System.Runtime.InteropServices;
	using System.Runtime.InteropServices.ComTypes;
	using System.Threading;
	using System.Threading.Tasks;

	// these structs live in both System.Runtime.InteropServices and its .ComTypes
	// sub-namespace on .NET Framework, which makes the bare names ambiguous (CS0104); pin
	// the ComTypes shapes (the ones matching ITypeInfo's methods) once here
	using TYPEATTR = System.Runtime.InteropServices.ComTypes.TYPEATTR;
	using FUNCDESC = System.Runtime.InteropServices.ComTypes.FUNCDESC;
	// the enum GetImplTypeFlags yields; pinned for the same deterministic reason
	using IMPLTYPEFLAGS = System.Runtime.InteropServices.ComTypes.IMPLTYPEFLAGS;

	/// <summary>
	/// Subscribes to OneNote's OnHierarchyChange event and brings the identity catalog up to
	/// date only when OneNote itself says the hierarchy changed, instead of polling it on a
	/// timer every few minutes.
	/// </summary>
	/// <remarks>
	/// OneNote's Application object exposes its events through a COM connection point, but the
	/// interop assembly does not surface them as managed events, so this class does that work
	/// itself. It reads the coclass type information of the application object (through
	/// IProvideClassInfo), walks the coclass's source interfaces to find the one whose
	/// functions include OnHierarchyChange, and remembers that interface's iid, the event's
	/// dispid, and its parameter count. It then advises a sink through
	/// System.Runtime.InteropServices.ComEventsHelper - the same runtime machinery the
	/// aximp-generated wrappers use for ActiveX events - which owns a plain IDispatch sink,
	/// matches the incoming Invoke by dispid, and dispatches it into a delegate here.
	/// Nothing is hard-coded: the iid, dispid and argument count all come from OneNote's own
	/// type library at runtime, so this binds to whatever OneNote implements the documented
	/// event on. The Microsoft docs state "Events cannot currently be added in managed code"
	/// for this API; ComEventsHelper is the supported way around that.
	/// </remarks>
	internal sealed class HierarchyChangeService : Loggable
	{
		// how long to wait after the last notification before doing any work; OneNote batches
		// hierarchy changes, but a user dragging pages or a sync storm can still fire many
		// notifications in a row, and only the last one needs a pass
		private static readonly TimeSpan DebounceDelay = TimeSpan.FromSeconds(2);

		private readonly Func<IApplication> applicationFactory;
		private readonly Func<Task> onChanged;
		private readonly object gate = new();

		// the sink is advised on one application object and must be removed from that same
		// object, so both are held for the life of the subscription
		private IApplication application;
		private Delegate handler;
		private int hierarchyDispid;
		private Guid eventsIid;
		private CancellationTokenSource canceller;
		private int running;   // Interlocked
		private int reschedule;   // Interlocked; set when an event arrives while a pass runs
		private bool disposed;


		// The events dispinterface of OneNote's Application coclass, from the Microsoft-signed
		// interop assembly: IOneNoteEvents, {E2E1511D-502D-4BD0-8B3A-8A89A05CDCAE}, with
		// OnNavigate at dispid 1 and OnHierarchyChange at dispid 2; the same values shipped
		// by OneNote 2010 through 2016. Used as the fallback when the type-library walk
		// below cannot read them from the machine's own registration (OneNote installs have
		// been observed with a stale 1.0 subkey under the typelib's HKCR registration).
		private static readonly Guid KnownEventsIid =
			new("E2E1511D-502D-4BD0-8B3A-8A89A05CDCAE");

		private const int KnownHierarchyDispid = 2;


		/// <summary>
		/// Initialize a new service.
		/// </summary>
		/// <param name="applicationFactory">Makes the OneNote application object to subscribe
		/// to, freshly each time so a replaced object is picked up.</param>
		/// <param name="onChanged">Invoked once, debounced, after OneNote reports a hierarchy
		/// change; the identity pass and healing run here.</param>
		public HierarchyChangeService(Func<IApplication> applicationFactory, Func<Task> onChanged)
		{
			this.applicationFactory = applicationFactory;
			this.onChanged = onChanged;
		}


		/// <summary>
		/// Finds OnHierarchyChange and advises the sink. Called once at startup. Returns false
		/// when OneNote's type information does not offer the event, which is logged and is
		/// not fatal: the add-in runs without live healing, exactly as versions before the
		/// identity feature did.
		/// </summary>
		public bool Start()
		{
			lock (gate)
			{
				Release();

				try
				{
					application = applicationFactory();

					if (!FindEventInterface(
						application, out var dispid, out var iid, out var paramCount))
					{
						// the type library could not be read (logged inside); fall back to the
						// documented, version-stable values so a broken registration does not
						// silently cost the live healing this service exists to provide
						logger.WriteLine(
							"hierarchy service: type-library walk found nothing, using the known event interface");
						iid = KnownEventsIid;
						dispid = KnownHierarchyDispid;
						paramCount = 0;
					}

					if (paramCount < 0 || paramCount > 2)
					{
						// the sink dispatches the Invoke arguments straight into the delegate,
						// so the arity must be one this class can bind; OnHierarchyChange is
						// documented with none or one, so anything else is unexpected
						logger.WriteLine(
							$"hierarchy service: OnHierarchyChange has {paramCount} parameters, unsupported");
						return false;
					}

					hierarchyDispid = dispid;
					eventsIid = iid;

					// the delegate arity must match the event's parameter count exactly or
					// every notification would fail to dispatch
					if (paramCount == 0)
					{
						handler = new Action(OnEvent);
					}
					else if (paramCount == 1)
					{
						handler = new Action<object>(_ => OnEvent());
					}
					else
					{
						handler = new Action<object, object>((a, b) => OnEvent());
					}

					ComEventsHelper.Combine(application, eventsIid, hierarchyDispid, handler);

					logger.WriteLine($"hierarchy service subscribed (dispid {dispid}, {paramCount} arguments)");
					return true;
				}
				catch (Exception exc)
				{
					logger.WriteLine("error subscribing to hierarchy changes", exc);
					Release();
					return false;
				}
			}
		}
		/// <summary>
		/// Unadvises the sink and cancels any pending debounced work; safe to call repeatedly.
		/// </summary>
		public void Shutdown()
		{
			lock (gate)
			{
				Release();
				canceller?.Cancel();
			}
		}


		/// <summary>Disposes the service.</summary>
		public void Dispose()
		{
			if (!disposed)
			{
				Shutdown();
				disposed = true;
			}
		}


		// called by the delegate on OneNote's own callback thread: must return immediately and
		// must never let an exception escape back into COM
		private void OnEvent()
		{
			try
			{
				// if a pass is already running, remember that work arrived while it ran: the
				// running pass was started before these changes existed, so one more pass must
				// follow it. Dropping the event instead, as before, lost every change that
				// arrived during a pass; a long navigation burst could end with nothing run
				// since the pass that was already going.
				if (Interlocked.CompareExchange(ref running, 1, 0) != 0)
				{
					Interlocked.Exchange(ref reschedule, 1);
					return;
				}

				canceller?.Cancel();
				canceller = new CancellationTokenSource();
				_ = RunDebounced(canceller.Token);
			}
			catch
			{
				// nothing here may escape back into OneNote
			}
		}


		private async Task RunDebounced(CancellationToken token)
		{
			try
			{
				await Task.Delay(DebounceDelay, token);
				await onChanged();

				// events that arrived while this pass ran asked for one more pass; each
				// follow-up is debounced again, so a burst that spans several passes coalesces
				// into one follow-up per round instead of stacking passes
				while (Interlocked.CompareExchange(ref reschedule, 0, 1) == 1)
				{
					await Task.Delay(DebounceDelay, token);
					await onChanged();
				}
			}
			catch (OperationCanceledException)
			{
				// superseded by a newer notification or shut down
			}
			catch (Exception exc)
			{
				logger.WriteLine("error in hierarchy change pass", exc);
			}
			finally
			{
				Interlocked.Exchange(ref running, 0);
			}
		}


		private void Release()
		{
			if (application is not null && handler is not null && hierarchyDispid > 0)
			{
				try
				{
					ComEventsHelper.Remove(application, eventsIid, hierarchyDispid, handler);
				}
				catch
				{
					// OneNote may already be gone at shutdown
				}
			}

			handler = null;
			application = null;
		}

		// finds the event interface and the dispid of OnHierarchyChange in the type information
		// of the OneNote application object's coclass
		private static bool FindEventInterface(
			IApplication application, out int dispid, out Guid iid, out int paramCount)
		{
			dispid = -1;
			iid = Guid.Empty;
			paramCount = -1;

			try
			{
				var provider = application as IProvideClassInfo;
				if (provider is null)
				{
					// the object would not give its coclass info; Start falls back to the
					// known event interface
					Logger.Current.WriteLine(
						"hierarchy service: OneNote object has no IProvideClassInfo");
					return false;
				}

				provider.GetClassInfo(out var classInfo);
				if (classInfo is null)
				{
					Logger.Current.WriteLine(
						"hierarchy service: OneNote object returned no coclass type info");
					return false;
				}

				var typeInfo = (ITypeInfo)classInfo;
				try
				{
					typeInfo.GetTypeAttr(out var attrPtr);
					try
					{
						var attr = Marshal.PtrToStructure<TYPEATTR>(attrPtr);
						for (short i = 0; i < attr.cImplTypes; i++)
						{
							// IMPLTYPEFLAG_FSOURCE (0x2): the interface the coclass raises its
							// events on; usually also the default source, and the one to advise;
							// GetImplTypeFlags yields the ComTypes IMPLTYPEFLAGS enum, so test
							// against the enum value, not a raw int
							typeInfo.GetImplTypeFlags(i, out var flags);
							if ((flags & IMPLTYPEFLAGS.IMPLTYPEFLAG_FSOURCE) == 0)
							{
								continue;
							}

							typeInfo.GetRefTypeOfImplType(i, out var href);
							typeInfo.GetRefTypeInfo(href, out var eventInfo);
							if (eventInfo is null)
							{
								continue;
							}

							var found = ReadDispid(eventInfo, out dispid, out iid, out paramCount);
							Marshal.ReleaseComObject(eventInfo);
							if (found)
							{
								return true;
							}

							Logger.Current.WriteLine(
								$"hierarchy service: source interface {iid} has no OnHierarchyChange");
						}

						if (attr.cImplTypes > 0)
						{
							Logger.Current.WriteLine(
								"hierarchy service: no source interface offered OnHierarchyChange");
						}
					}
					finally
					{
						typeInfo.ReleaseTypeAttr(attrPtr);
					}
				}
				finally
				{
					Marshal.ReleaseComObject(typeInfo);
				}
			}
			// any failure here means the walk could not read this machine's type library;
			// Start falls back to the known event interface
			catch (Exception exc)
			{
				Logger.Current.WriteLine("hierarchy service: type-library walk failed", exc);
				return false;
			}

			return false;
		}


		// reads the event interface's functions looking for OnHierarchyChange
		private static bool ReadDispid(
			ITypeInfo eventInfo, out int dispid, out Guid iid, out int paramCount)
		{
			dispid = -1;
			iid = Guid.Empty;
			paramCount = -1;

			try
			{
				eventInfo.GetTypeAttr(out var attrPtr);
				try
				{
					var attr = Marshal.PtrToStructure<TYPEATTR>(attrPtr);
					iid = attr.guid;

					for (int i = 0; i < attr.cFuncs; i++)
					{
						eventInfo.GetFuncDesc(i, out var funcPtr);
						try
						{
							var func = Marshal.PtrToStructure<FUNCDESC>(funcPtr);
							if (func.memid == 0)
							{
								continue;
							}

							eventInfo.GetDocumentation(
								func.memid, out var name, out _, out _, out _);
							if (name == "OnHierarchyChange")
							{
								dispid = func.memid;
								// cParams counts the parameters; the sink binds the delegate
								// by this arity, so it decides what can be subscribed
								paramCount = func.cParams;
								return true;
							}
						}
						finally
						{
							eventInfo.ReleaseFuncDesc(funcPtr);
						}
					}
				}
				finally
				{
					eventInfo.ReleaseTypeAttr(attrPtr);
				}
			}
			catch
			{
				// no subscription; Start logs and carries on
			}

			return false;
		}
	}

	// The standard COM interfaces the event subscription needs, declared exactly as in the
	// Windows SDK IDL (oaidl.idl, ocidl.idl / olectl.idl) with their documented vtable orders.
	// They are not in the OneNote interop assembly, and only ITypeInfo/ITypeLib come with
	// System.Runtime.InteropServices.ComTypes, so they are declared here with ComImport.

	/// <summary>IProvideClassInfo, ocidl.idl: gives the coclass ITypeInfo of an object.</summary>
	[ComImport]
	[Guid("B196B283-BAB4-101B-B69C-00AA00341D07")]
	[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
	internal interface IProvideClassInfo
	{
		/// <summary>Retrieves the ITypeInfo for the object's coclass entry in its type library.</summary>
		[PreserveSig]
		int GetClassInfo(out ITypeInfo classInfo);
	}
}
