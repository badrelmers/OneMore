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
	/// functions include OnHierarchyChange, and remembers both that interface's iid and the
	/// event's dispid. It then advises a plain IDispatch sink that turns the matching Invoke
	/// into a callback here. Nothing is hard-coded: the iid and dispid come from OneNote's own
	/// type library at runtime, so this binds to whatever OneNote implements the documented
	/// event on. The Microsoft docs state "Events cannot currently be added in managed code"
	/// for this API; a connection-point sink is the way around that.
	/// </remarks>
	internal sealed class HierarchyChangeService : Loggable
	{
		// how long to wait after the last notification before doing any work; OneNote batches
		// hierarchy changes, but a user dragging pages or a sync storm can still fire many
		// notifications in a row, and only the last one needs a pass
		private static readonly TimeSpan DebounceDelay = TimeSpan.FromSeconds(2);

		private const int E_NOTIMPL = unchecked((int)0x80004001);

		private readonly Func<IApplication> applicationFactory;
		private readonly Func<Task> onChanged;
		private readonly object gate = new();

		private Sink sink;
		private IConnectionPoint point;
		private int cookie;
		private int hierarchyDispid;
		private CancellationTokenSource canceller;
		private int running;   // Interlocked
		private bool disposed;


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
					var application = applicationFactory();

					if (!FindEventInterface(application, out var dispid, out var iid))
					{
						logger.WriteLine(
							"hierarchy service could not find OnHierarchyChange in OneNote's type info");
						return false;
					}

					hierarchyDispid = dispid;

					if (application is not IConnectionPointContainer container)
					{
						logger.WriteLine("hierarchy service: application has no connection points");
						return false;
					}

					var findIid = iid;
					container.FindConnectionPoint(ref findIid, out point);
					if (point is null)
					{
						logger.WriteLine("hierarchy service could not find the event connection point");
						return false;
					}

					sink = new Sink(this);
					point.Advise(sink, out cookie);

					logger.WriteLine($"hierarchy service subscribed (dispid {dispid})");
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

		// called by the sink on OneNote's own callback thread: must return immediately and
		// must never let an exception escape back into COM
		private void OnEvent()
		{
			try
			{
				// if a pass is already running, the events that arrived while it ran will be
				// covered by the pass that follows them; drop this one instead of stacking work
				if (Interlocked.CompareExchange(ref running, 1, 0) != 0)
				{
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
			if (point is not null)
			{
				try
				{
					if (cookie != 0)
					{
						point.Unadvise(cookie);
					}
				}
				catch
				{
					// OneNote may already be gone at shutdown
				}

				try
				{
					Marshal.ReleaseComObject(point);
				}
				catch
				{
					// already released
				}

				point = null;
				cookie = 0;
			}

			sink = null;
		}


		// finds the event interface and the dispid of OnHierarchyChange in the type information
		// of the OneNote application object's coclass
		private static bool FindEventInterface(
			IApplication application, out int dispid, out Guid iid)
		{
			dispid = -1;
			iid = Guid.Empty;

			try
			{
				if (application is not IProvideClassInfo provider)
				{
					return false;
				}

				provider.GetClassInfo(out var classInfo);
				if (classInfo is null)
				{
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
							// events on; usually also the default source, and the one to advise
							typeInfo.GetImplTypeFlags(i, out var flags);
							if ((flags & 0x2) == 0)
							{
								continue;
							}

							typeInfo.GetRefTypeOfImplType(i, out var href);
							typeInfo.GetRefTypeInfo(href, out var eventInfo);
							if (eventInfo is null)
							{
								continue;
							}

							var found = ReadDispid(eventInfo, out dispid, out iid);
							Marshal.ReleaseComObject(eventInfo);
							if (found)
							{
								return true;
							}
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
			// any failure here means no subscription; Start logs and carries on
			catch
			{
				return false;
			}

			return false;
		}


		// reads the event interface's functions looking for OnHierarchyChange
		private static bool ReadDispid(ITypeInfo eventInfo, out int dispid, out Guid iid)
		{
			dispid = -1;
			iid = Guid.Empty;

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

		// a classic IDispatch sink; OneNote invokes the event dispid on it. Only Invoke does
		// anything; the other members return E_NOTIMPL, which is all a connection point needs
		// from a sink that only consumes events. Declared here because the interop assembly
		// does not offer one and managed events are not supported for OneNote's Application.
		[ComVisible(true)]
		[ClassInterface(ClassInterfaceType.None)]
		private sealed class Sink : IDispatch
		{
			private readonly HierarchyChangeService owner;

			public Sink(HierarchyChangeService owner)
			{
				this.owner = owner;
			}


			public int GetTypeInfoCount(out int pctinfo)
			{
				pctinfo = 0;
				return E_NOTIMPL;
			}


			public int GetTypeInfo(int iTInfo, int lcid, out IntPtr pTypeInfo)
			{
				pTypeInfo = IntPtr.Zero;
				return E_NOTIMPL;
			}


			public int GetIDsOfNames(
				[In] ref Guid riid, IntPtr rgszNames, int cNames, int lcid, IntPtr rgDispId)
			{
				return E_NOTIMPL;
			}


			public int Invoke(
				int dispIdMember, [In] ref Guid riid, int lcid, ushort wFlags,
				ref DISPPARAMS dispParams, IntPtr varResult, IntPtr pExcepInfo, IntPtr puArgErr)
			{
				if (dispIdMember == owner.hierarchyDispid)
				{
					owner.OnEvent();
				}

				return 0;
			}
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


	/// <summary>IConnectionPointContainer, ocidl.idl / olectl.idl.</summary>
	[ComImport]
	[Guid("B196B284-BAB4-101B-B69C-00AA00341D07")]
	[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
	internal interface IConnectionPointContainer
	{
		/// <summary>Enumerates the connection points.</summary>
		[PreserveSig]
		int EnumConnectionPoints(out IntPtr enumPoints);

		/// <summary>Finds the connection point for the given interface iid.</summary>
		[PreserveSig]
		int FindConnectionPoint(ref Guid iid, out IConnectionPoint point);
	}


	/// <summary>IConnectionPoint, ocidl.idl / olectl.idl.</summary>
	[ComImport]
	[Guid("B196B286-BAB4-101B-B69C-00AA00341D07")]
	[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
	internal interface IConnectionPoint
	{
		/// <summary>Gets the iid of the interface this point fires.</summary>
		[PreserveSig]
		int GetConnectionInterface(out Guid iid);

		/// <summary>Gets the container of this point.</summary>
		[PreserveSig]
		int GetConnectionPointContainer(out IConnectionPointContainer container);

		/// <summary>Advises the sink; the cookie unadvises it.</summary>
		[PreserveSig]
		int Advise(object sink, out int cookie);

		/// <summary>Unadvises the sink with the cookie Advise returned.</summary>
		[PreserveSig]
		int Unadvise(int cookie);

		/// <summary>Enumerates the current connections.</summary>
		[PreserveSig]
		int EnumConnections(out IntPtr enumConnections);
	}


	/// <summary>
	/// IDispatch, oaidl.idl, as a sink answers it: only Invoke is real, the rest are
	/// E_NOTIMPL stubs. A connection point keeps an advise sink that answers IDispatch this way.
	/// </summary>
	[ComImport]
	[Guid("00020400-0000-0000-C000-000000000046")]
	[InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
	internal interface IDispatch
	{
		/// <summary>Says how many type infos; zero here.</summary>
		[PreserveSig]
		int GetTypeInfoCount(out int count);

		/// <summary>Not implemented by this sink.</summary>
		[PreserveSig]
		int GetTypeInfo(int index, int lcid, out IntPtr typeInfo);

		/// <summary>Not implemented by this sink.</summary>
		[PreserveSig]
		int GetIDsOfNames(
			ref Guid iid, IntPtr names, int count, int lcid, IntPtr dispIds);

		/// <summary>The event notification: OneNote invokes the event dispid here.</summary>
		[PreserveSig]
		int Invoke(
			int dispid, ref Guid iid, int lcid, ushort flags,
			ref DISPPARAMS parameters, IntPtr result, IntPtr exceptionInfo, IntPtr argError);
	}
}
