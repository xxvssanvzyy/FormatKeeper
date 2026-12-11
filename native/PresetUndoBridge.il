.assembly extern mscorlib {}
.assembly PresetUndoBridge {}
.module PresetUndoBridge.xll

.class public abstract sealed Bridge extends [mscorlib]System.Object
{
    .field private static native int registerCommand
    .field private static native int undoCommand

    .method public static void modopt([mscorlib]System.Runtime.CompilerServices.CallConvStdcall) SetCallbacks(native int onRegister, native int onUndo) cil managed
    {
        .export [1] as SetCallbacks
        .maxstack 1
        ldarg.0
        stsfld native int Bridge::registerCommand
        ldarg.1
        stsfld native int Bridge::undoCommand
        ret
    }

    .method public static int32 modopt([mscorlib]System.Runtime.CompilerServices.CallConvStdcall) xlAutoOpen() cil managed
    {
        .export [2] as xlAutoOpen
        .maxstack 2
        ldsfld native int Bridge::registerCommand
        dup
        brfalse.s Unavailable
        calli unmanaged stdcall int32()
        ret
        Unavailable: pop
        ldc.i4.0
        ret
    }

    .method public static int32 modopt([mscorlib]System.Runtime.CompilerServices.CallConvStdcall) PresetUndoCommand() cil managed
    {
        .export [3] as PresetUndoCommand
        .maxstack 2
        ldsfld native int Bridge::undoCommand
        dup
        brfalse.s Unavailable
        calli unmanaged stdcall int32()
        ret
        Unavailable: pop
        ldc.i4.0
        ret
    }
}
