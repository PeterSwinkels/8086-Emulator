'This module's imports and settings.
Option Compare Binary
Option Explicit On
Option Infer Off
Option Strict On

Imports Emulator8086Program.CPU8086Class
Imports System
Imports System.Collections.Generic
Imports System.Convert
Imports System.Drawing
Imports System.Environment
Imports System.Globalization
Imports System.IO
Imports System.Linq
Imports System.Math
Imports System.Text
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows
Imports System.Windows.Forms

'This module contains this program's core procedures.
Public Module CoreModule
   'This structure defines the a command's remainder yet to be parsed and an element that has been extracted.
   Private Structure ParsedStr
      Public Element As String     'Defines an element in a command that has been extracted during parsing.
      Public Remainder As String   'Defines the command's remainder yet to be parsed.
   End Structure

   Private Const ASSIGNMENT_OPERATOR As Char = "="c                                    'Defines the assignment operator for operands.
   Private Const CHARACTER_OPERAND_DELIMITER As Char = "'"c                            'Defines a character operand's delimiter.
   Private Const DEFAULT_DISASSEMBLY_COUNT As Integer = &H10%                          'Defines the default number of bytes disassembled.
   Private Const DEFAULT_MEMORY_DUMP_COUNT As Integer = &H100%                         'Defines the default memory size.
   Private Const ESCAPE_CHARACTER As Byte = &H2F%                                      'Defines the escape character used in output.
   Private Const EXECUTABLE_FILTER As String = "Executable (*.com;*.exe)|*.com;*.exe"  'Defines the file dialog filter for executable files.
   Private Const MEMORY_OPERAND_END As Char = "]"c                                     'Defines a memory operand's first character.
   Private Const MEMORY_OPERAND_START As Char = "["c                                   'Defines a memory operand's last character.
   Private Const SCRIPT_COMMENT As Char = "#"c                                         'Defines a script comment.
   Private Const SCRIPT_FILTER As String = "Scripts (*.txt)|*.txt"                     'Defines the file dialog filter for script files.
   Private Const SCRIPT_HEADER As String = "[SCRIPT]"                                  'Defines the script file header.
   Private Const STRING_OPERAND_DELIMITER As Char = """"c                              'Defines a string operand's delimiter.
   Private Const VALUES_OPERAND_END As Char = "}"c                                     'Defines a values operand's end.
   Private Const VALUES_OPERAND_START As Char = "{"c                                   'Defines a values operand's start.

   Public WithEvents CPU As New CPU8086Class                  'Contains a reference to the CPU 8086 class.
   Public WithEvents ScreenRefresh As Forms.Timer             'Contains a reference to the screen refresh timer class.
   Private WithEvents Assembler As New AssemblerClass         'Contains a reference to the assembler class.
   Private WithEvents Disassembler As New DisassemblerClass   'Contains a reference to the disassembler class.

   Public AssemblyModeOn As Boolean = False             'Indicates whether input is interpreted as assembly language.
   Public DMA As New DMAClass                           'Contains a reference to the 8237 DMA controller.
   Public Output As TextBox = Nothing                   'Contains a reference to an output.
   Public Memory As New MemoryClass                     'Contains a reference to the emulated memory.
   Public MSDOS As New MSDOSClass                       'Contains a reference to the emulated MS-DOS.
   Public PC_Speaker As PCSpeakerClass = Nothing        'Contains a reference to the PC-Speaker class.
   Public PIC As New PICClass                           'Contains a reference to the 8259 Programmable Interrupt Controller.
   Public PIT As New PITClass                           'Contains a reference to the 8253 Programmable Interval Timer class.
   Public PPI As New PPIClass                           'Contains a reference to the 8255 Programmable Peripheral Interface .
   Public RTC As New RTCClass                           'Contains a reference to the Real Time Clock.
   Public StopSearch As Boolean = False                 'Indicates whether or not a memory search will be stopped.
   Public VideoAdapter As VideoAdapterClass = Nothing   'Contains a reference to the video adapter used.

   Public ReadOnly CPU_EVENT As New StringBuilder                                                                                                                                                                                                                                        'Contains CPU event specific text.
   Public ReadOnly EGA As New EGAClass                                                                                                                                                                                                                                                   'Contains a reference to the EGA class.
   Public ReadOnly ESCAPE_BYTE As Func(Of Byte, String) = Function([Byte] As Byte) If([Byte] >= ToByte(" "c) AndAlso [Byte] <= ToByte("~"c), If([Byte] = ESCAPE_CHARACTER, New String(ToChar(ESCAPE_CHARACTER), count:=2), ToChar([Byte])), $"{ToChar(ESCAPE_CHARACTER)}{[Byte]:X2}")    'Returns the specified byte as either a character or escape sequence.
   Public ReadOnly MCC As New MCCClass                                                                                                                                                                                                                                                   'Contains the 6845 Motorola CRT Controller.
   Public ReadOnly SET_BIT As Func(Of Integer, Boolean, Integer, Integer) = Function(Value As Integer, Bit As Boolean, Index As Integer) If(Bit, Value Or (&H1% << Index), Value And ((&H1% << Index) Xor &HFFFF%))                                                                      'Returns the specified value with the specified bit set to the specified value.
   Public ReadOnly SYNCHRONIZER As New Object                                                                                                                                                                                                                                            'Contains the object used to synchronize threads.
   Public ReadOnly VGA As New VGAClass                                                                                                                                                                                                                                                   'Contains a reference to the VGA class.

   Private ReadOnly GET_OPERAND As Func(Of String, String) = Function(Input As String) (Input.Substring(Input.IndexOf(ASSIGNMENT_OPERATOR) + 1))                                                                                                            'Returns the specified input's operand.
   Private ReadOnly IS_CHARACTER_OPERAND As Func(Of String, Boolean) = Function(Operand As String) (Operand.Trim().StartsWith(CHARACTER_OPERAND_DELIMITER) AndAlso Operand.Trim().EndsWith(CHARACTER_OPERAND_DELIMITER) AndAlso Operand.Trim().Length = 3)  'Indicates whether the specified operand is a character.
   Private ReadOnly IS_MEMORY_OPERAND As Func(Of String, Boolean) = Function(Operand As String) (Operand.Trim().StartsWith(MEMORY_OPERAND_START) AndAlso Operand.Trim().EndsWith(MEMORY_OPERAND_END))                                                       'Indicates whether the specified operand is a memory location.
   Private ReadOnly IS_SEGMENT_PREFIX As Func(Of OpcodesE, Boolean) = Function(Opcode As OpcodesE) {OpcodesE.CS, OpcodesE.DS, OpcodesE.ES, OpcodesE.SS}.Contains(Opcode)                                                                                    'Indicates whether the specified opcode is a segment prefix.
   Private ReadOnly IS_STRING_OPERAND As Func(Of String, Boolean) = Function(Operand As String) (Operand.Trim().StartsWith(STRING_OPERAND_DELIMITER) AndAlso Operand.Trim().EndsWith(STRING_OPERAND_DELIMITER))                                             'Indicates whether the specified operand is a string.
   Private ReadOnly IS_VALUES_OPERAND As Func(Of String, Boolean) = Function(Operand As String) (Operand.Trim().StartsWith(VALUES_OPERAND_START) AndAlso Operand.Trim().EndsWith(VALUES_OPERAND_END))                                                       'Indicates whether the specified operand is an array of values.
   Private ReadOnly REMOVE_DELIMITERS As Func(Of String, String) = Function(Operand As String) (Operand.Substring(1, Operand.Length - 2))                                                                                                                   'Returns the specified operand with its first and last character removed.

   'This procedure translates the specified memory operands to a flat memory address and returns the result.
   Private Function AddressFromOperand(Operand As String) As Integer?
      Try
         Dim Offset As New Integer?
         Dim Parsed As New ParsedStr
         Dim Segment As New Integer?

         If IS_MEMORY_OPERAND(Operand) Then Operand = REMOVE_DELIMITERS(Operand)

         Parsed.Remainder = Operand

         Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=Nothing, Ending:=":"c)
         Segment = GetLiteral(Parsed.Element, Is8Bit:=False)

         Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=Nothing, Ending:=Nothing)
         Offset = GetLiteral(Parsed.Element, Is8Bit:=False)

         If Segment IsNot Nothing AndAlso Offset IsNot Nothing Then Return (CInt(Segment) << &H4%) + CInt(Offset)
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure translates the specified assembly code to opcodes.
   Public Sub Assemble(Optional Input As String = Nothing, Optional StartAddress As Integer? = Nothing)
      Try
         Dim Opcodes As New List(Of Byte)
         Static Address As New Integer
         Static PreviousAddress As New Integer

         If AssemblyModeOn Then
            Select Case Input.Trim()
               Case Nothing
                  AssemblyModeOn = False
                  Output.AppendText($"Done.{NewLine}")
               Case "*"c
                  Address = PreviousAddress
                  Output.AppendText($"Address reset to: {Address:X8}.{NewLine}")
               Case "?"c
                  Output.AppendText($"{My.Resources.Assembler}{NewLine}")
               Case Else
                  Opcodes = Assembler.Assemble(Address, Input)
                  If Opcodes Is Nothing Then
                     Output.AppendText($"{Input}{NewLine}")
                  ElseIf Opcodes.Count = 0 Then
                     Output.AppendText($"{Input}{NewLine}")
                     Output.AppendText($"Undefined error.{NewLine}")
                  Else
                     Output.AppendText($"{Address:X8}   {Input,-25} -> {String.Join(Nothing, (From Opcode In Opcodes Select Opcode.ToString("X2")).ToArray())}{NewLine}")
                     Memory.PutRange(Address, Opcodes.ToArray())
                     PreviousAddress = Address
                     Address = (Address + Opcodes.Count) And MemoryClass.ADDRESS_MASK
                  End If
            End Select
         ElseIf StartAddress IsNot Nothing Then
            Address = CInt(StartAddress) And MemoryClass.ADDRESS_MASK
            PreviousAddress = Address
            AssemblyModeOn = True
            Output.AppendText($"Assembler started at 0x{Address:X8}.{NewLine}")
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure handles any exceptions raised by the assembler.
   Private Sub Assembler_HandleError(AssemblerExceptionO As Exception) Handles Assembler.HandleError
      Try
         Output.AppendText($"Assembler error: {AssemblerExceptionO.Message}{NewLine}")
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure handles the emulated CPU's halt events.
   Private Sub CPU_Halt() Handles CPU.Halt
      Try
         CPU.ClockToken.Cancel()
         SyncLock SYNCHRONIZER
            CPU_EVENT.Append($"Halted.{NewLine}")
         End SyncLock
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure handles the emulated CPU's interrupt events.
   Private Sub CPU_Interrupt(Vector As Integer, AH As Integer) Handles CPU.Interrupt
      Try
         If Not HandleInterrupt(Vector, AH) Then
            CPU.ClockToken.Cancel()
            SyncLock SYNCHRONIZER
               CPU_EVENT.Append($"INT {Vector:X}, {AH:X}{NewLine}")
            End SyncLock
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure handles the emulated CPU's I/O read events.
   Private Sub CPU_ReadIOPort(Port As Integer, ByRef Value As Integer, Is8Bit As Boolean) Handles CPU.ReadIOPort
      Try
         Dim NewValue As Integer? = If(Is8Bit, ReadIOPort(Port), (ReadIOPort(Port) << &H8%) Or ReadIOPort(Port + &H1%))

         If NewValue Is Nothing Then
            CPU.ClockToken.Cancel()
            SyncLock SYNCHRONIZER
               CPU_EVENT.Append($"IN {If(Is8Bit, "AL", "AX")}, {If(Is8Bit, $"{Port:X}", $"{Port:X}-{Port + &H1%:X}")}{NewLine}")
            End SyncLock
         Else
            Value = CInt(NewValue)
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure handles CPU tracing events.
   Private Sub CPU_Trace() Handles CPU.Trace
      Try
         Dim Address As New Integer?
         Dim FlatCSIP As Integer = CPU.GET_FLAT_CS_IP()
         Dim Opcode As New OpcodesE
         Dim Override As New SegmentRegistersE?
         Dim ParsedAddress As New Integer
         Static Code As String = Nothing
         Static CheckForAddress As Boolean = False
         Static SegmentPrefix As String = Nothing

         SyncLock SYNCHRONIZER
            If CheckForAddress Then
               If Code IsNot Nothing AndAlso Code.Contains(MEMORY_OPERAND_START) AndAlso Code.Contains(MEMORY_OPERAND_END) Then
                  Address = CPU.AddressFromOperand(MemoryOperandsE.LAST).FlatAddress

                  If Address Is Nothing AndAlso Integer.TryParse(ParseElement(Code, $"{MEMORY_OPERAND_START}{Disassembler.HEXADECIMAL_PREFIX}", MEMORY_OPERAND_END).Element, NumberStyles.HexNumber, CultureInfo.InvariantCulture, ParsedAddress) Then
                     Override = CPU.LastOverride
                     Address = (CPU.Registers(If(Override Is Nothing, SegmentRegistersE.DS, Override)) << &H4%) + ParsedAddress
                  End If

                  GenerateAddressContent(Address)
               ElseIf Code IsNot Nothing AndAlso (Code.Contains("LODSB") OrElse Code.Contains("LODSW")) Then
                  Override = CPU.LastOverride
                  Address = (CPU.Registers(If(Override Is Nothing, SegmentRegistersE.DS, Override)) << &H4%) + ((CPU.Registers(Registers16BitE.SI) + If(CBool(CPU.Registers(FlagRegistersE.DF)), 1, -1)) And &HFFFF%)
                  GenerateAddressContent(Address)
               ElseIf Code IsNot Nothing AndAlso {"SCASB", "SCASW", "STOSB", "STOSW"}.Any(Function(OpcodeText As String) Code.Contains(OpcodeText)) Then
                  Override = CPU.LastOverride
                  Address = (CPU.Registers(If(Override Is Nothing, SegmentRegistersE.ES, Override)) << &H4%) + ((CPU.Registers(Registers16BitE.DI) + If(CBool(CPU.Registers(FlagRegistersE.DF)), 1, -1)) And &HFFFF%)
                  GenerateAddressContent(Address)
               ElseIf Code IsNot Nothing AndAlso {"CMPSB", "CMPSW", "MOVSB", "MOVSW"}.Any(Function(OpcodeText As String) Code.Contains(OpcodeText)) Then
                  Override = CPU.LastOverride
                  Address = (CPU.Registers(If(Override Is Nothing, SegmentRegistersE.DS, Override)) << &H4%) + ((CPU.Registers(Registers16BitE.SI) + If(CBool(CPU.Registers(FlagRegistersE.DF)), 1, -1)) And &HFFFF%)
                  GenerateAddressContent(Address, AddNewLine:=False)

                  Address = (CPU.Registers(SegmentRegistersE.ES) << &H4%) + ((CPU.Registers(Registers16BitE.DI) + If(CBool(CPU.Registers(FlagRegistersE.DF)), 1, -1)) And &HFFFF%)
                  GenerateAddressContent(Address)
               Else
                  CPU_EVENT.Append($"{NewLine}")
               End If
            Else
               Opcode = DirectCast(Memory(FlatCSIP), OpcodesE)

               Select Case Opcode
                  Case OpcodesE.REPNE, OpcodesE.REPZ
                     Code = Disassemble(Memory.AsArray, FlatCSIP, Count:=&H2%)
                     If IS_SEGMENT_PREFIX(DirectCast(Memory((FlatCSIP + &H1%) And MemoryClass.ADDRESS_MASK), OpcodesE)) Then
                        Code = $"{Code}{Disassemble(Memory.AsArray, (FlatCSIP + &H2%) And MemoryClass.ADDRESS_MASK, Count:=&H1%)}"
                     End If
                  Case Else
                     Code = Disassemble(Memory.AsArray, FlatCSIP, Count:=&H1%)
               End Select

               If Code IsNot Nothing Then
                  If SegmentPrefix IsNot Nothing Then
                     Code = $"{SegmentPrefix}{Code}"
                     SegmentPrefix = Nothing
                  End If
                  If IS_SEGMENT_PREFIX(Opcode) Then
                     CPU_EVENT.Append($"(segment prefix){NewLine}")
                  Else
                     CPU_EVENT.Append($"{Code}{GetRegisterValues()}{NewLine}")
                  End If
               End If

               If IS_SEGMENT_PREFIX(Opcode) Then
                  SegmentPrefix = Disassemble(Memory.AsArray, FlatCSIP, Count:=&H1%)
               End If
            End If

            CheckForAddress = Not CheckForAddress
         End SyncLock
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure handles the emulated CPU's I/O write events.
   Private Sub CPU_WriteIOPort(Port As Integer, Value As Integer, Is8Bit As Boolean) Handles CPU.WriteIOPort
      Try
         If Not If(Is8Bit, WriteIOPort(Port, Value), WriteIOPort(Port, Value >> &H8%) AndAlso WriteIOPort(Port + &H1%, Value And &HFF%)) Then
            CPU.ClockToken.Cancel()
            SyncLock SYNCHRONIZER
               CPU_EVENT.Append($"OUT {If(Is8Bit, $"{Port:X}", $"{Port:X}-{Port + &H1%:X}")}, {If(Is8Bit, $"{Value:X2}", $"{Value:X4}")}{NewLine}")
            End SyncLock
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure disassembles the specified code and returns the resulting lines of code.
   Private Function Disassemble(Code() As Byte, Position As Integer, Optional Count As Integer? = Nothing) As String
      Try
         Dim Disassembly As New StringBuilder
         Dim EndPosition As New Integer
         Dim HexadecimalCode As String = Nothing
         Dim Instruction As String = Nothing
         Dim PreviousPosition As New Integer

         If Count Is Nothing Then Count = DEFAULT_DISASSEMBLY_COUNT

         EndPosition = If(CInt(Count) = &H0%, Code.Count, Position + CInt(Count))

         With Disassembler
            Do Until Position >= EndPosition OrElse Position > Memory.AsArray.GetUpperBound(0)
               PreviousPosition = Position + &H1%
               Instruction = .Disassemble(Code, Position)
               HexadecimalCode = .BytesToHexadecimal(.GetBytes(Code, PreviousPosition - &H1%, (Position - PreviousPosition) + &H1%), NoPrefix:=True, Reverse:=False)
               Disassembly.Append($"{(PreviousPosition - &H1%):X8} {HexadecimalCode,-25}{Instruction}{NewLine}")
            Loop
         End With

         Return Disassembly.ToString()
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure displays the specified exception message.
   Public Sub DisplayException(Message As String)
      Try
         If Output Is Nothing Then
            MessageBox.Show(Message, My.Application.Info.Title, MessageBoxButtons.OK, MessageBoxIcon.Error)
         Else
            SyncLock SYNCHRONIZER
               CPU_EVENT.Append($"{Message}{NewLine}")
            End SyncLock
         End If
      Catch
         Application.Exit()
      End Try
   End Sub

   'This procedure returns the position inside the specified bytes of the bytes to search for if found.
   Public Function FindBytes(Bytes() As Byte, BytesToFind() As Byte, Optional Offset As Integer = 0) As Integer
      Try
         Dim Found As New Boolean
         Dim MaximumIndex As Integer = Bytes.Length - BytesToFind.Length
         Dim Position As Integer = -1

         For Index As Integer = Offset To MaximumIndex
            If Bytes(Index) = BytesToFind(0) Then

               Found = True

               For OtherIndex As Integer = 1 To BytesToFind.Length - 1
                  If Not Bytes(Index + OtherIndex) = BytesToFind(OtherIndex) Then
                     Found = False
                     Exit For
                  End If
               Next OtherIndex
               If Found Then
                  Position = Index
                  Exit For
               End If
            End If
         Next Index

         Return Position
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return -1
   End Function

   'This procedure generates the output for the contents of the specified memory address.
   Private Sub GenerateAddressContent(Address As Integer?, Optional AddNewLine As Boolean = True)
      Try
         If Address Is Nothing Then
            CPU_EVENT.Append($"{MEMORY_OPERAND_START}0x???{MEMORY_OPERAND_END} = ???{NewLine}")
         Else
            Address = Address And MemoryClass.ADDRESS_MASK
            CPU_EVENT.Append($"{MEMORY_OPERAND_START}0x{Address:X8}{MEMORY_OPERAND_END} = {GetMemoryValue(CInt(Address))}")
         End If

         If AddNewLine Then CPU_EVENT.Append(NewLine)
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub


   'This procedure returns the dword at the specified adddress.
   Public Function GetDWord(Address As Integer) As Long
      Try
         Dim Offset As Integer = Address And &HFFFF%
         Dim Segment As Integer = Address And &HF0000%

         Return Memory(Segment + Offset) Or (CInt(Memory(Segment + ((Offset + &H1%) And &HFFFF%))) << &H8%) Or (CInt(Memory(Segment + ((Offset + &H2%) And &HFFFF%))) << &H10%) Or (CInt(Memory(Segment + ((Offset + &H3%) And &HFFFF%))) << &H18%)
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure returns the literal value represented by a command element.
   Private Function GetLiteral(Element As String, Is8Bit As Boolean) As Integer?
      Try
         Dim Address As New Integer?
         Dim Buffer As New Integer
         Dim Literal As New Integer?
         Dim Parsed As New ParsedStr
         Dim Register As Object = Nothing

         If Element IsNot Nothing Then
            If IS_CHARACTER_OPERAND(Element) Then
               Literal = ToByte(Element.Chars(1))
            ElseIf IS_MEMORY_OPERAND(Element) Then
               Address = AddressFromOperand(Element.Trim())
               If Address IsNot Nothing Then Literal = If(Is8Bit, Memory(CInt(Address)), Memory.GetWord(CInt(Address)))
            ElseIf Integer.TryParse(Element, NumberStyles.HexNumber, Nothing, Buffer) Then
               Literal = Buffer
            Else
               Register = GetRegisterByName(Element.Trim().ToUpper())
               If Register IsNot Nothing Then Literal = CPU.Registers(Register)
            End If
         End If

         If Literal IsNot Nothing AndAlso Literal.Value > If(Is8Bit, &HFF%, &HFFFF%) Then Literal = New Integer?

         Return Literal
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure returns a memory dump.
   Private Function GetMemoryDump(AllHexadecimal As Boolean, Offset As Integer, Optional Count As Integer? = Nothing) As String
      Try
         Dim Dump As New StringBuilder

         If Count Is Nothing Then Count = DEFAULT_MEMORY_DUMP_COUNT
         If Offset + Count >= Memory.Length Then Count = Memory.Length - Offset

         With Dump
            If Offset > MemoryClass.ADDRESS_MASK Then
               .Append($"Address is out of range.{NewLine}{NewLine}")
            Else
               If AllHexadecimal Then
                  Memory.GetRange(Offset, CInt(Count)).ToList().ForEach(Sub([Byte] As Byte) .Append($"{[Byte]:X2} "))
               Else
                  Memory.GetRange(Offset, CInt(Count)).ToList().ForEach(Sub([Byte] As Byte) .Append(ESCAPE_BYTE([Byte])))
               End If
            End If
            .Append($"{NewLine}{NewLine}")
         End With

         Return Dump.ToString()
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure returns the specified memory location's value.
   Private Function GetMemoryValue(Address As Integer) As String
      Dim Word As Integer = Memory.GetWord(Address)

      Return $"Byte = 0x{Memory(Address):X2}   Word = 0x{Memory.GetWord(Address):X4}   Characters = '{ESCAPE_BYTE(CByte((Word And &HFF00%) >> &H8%))}{ESCAPE_BYTE(CByte(Word And &HFF%))}'{NewLine}"
   End Function

   'This procedure returns the emulated CPU register with the specified name.
   Private Function GetRegisterByName(Name As String, Optional ByRef Is8Bit As Boolean = Nothing) As Object
      Try
         Is8Bit = True

         For Each Register As FlagRegistersE In [Enum].GetValues(GetType(FlagRegistersE))
            If Register.ToString() = Name Then Return Register
         Next Register

         For Each Register As SubRegisters8BitE In [Enum].GetValues(GetType(SubRegisters8BitE))
            If Register.ToString() = Name Then Return Register
         Next Register

         Is8Bit = False

         For Each Register As Registers16BitE In [Enum].GetValues(GetType(Registers16BitE))
            If Register.ToString() = Name Then Return Register
         Next Register

         For Each Register As SegmentRegistersE In [Enum].GetValues(GetType(SegmentRegistersE))
            If Register.ToString() = Name Then Return Register
         Next Register
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure returns the values of all the emulated CPU registers.
   Private Function GetRegisterValues() As String
      Try
         Dim Values As New StringBuilder

         With Values
            For Each Register As Registers16BitE In [Enum].GetValues(GetType(Registers16BitE))
               .Append($"{Register} = {CPU.Registers(Register):X4} ")
            Next Register
            .Append(NewLine)

            For Each Register As SegmentRegistersE In [Enum].GetValues(GetType(SegmentRegistersE))
               .Append($"{Register} = {CPU.Registers(Register):X4} ")
            Next Register
            .Append(NewLine)

            For Each Flag As FlagRegistersE In [Enum].GetValues(GetType(FlagRegistersE))
               If Flag >= &H0% AndAlso Flag <= &HF% Then .Append($"{Flag} = {Abs(CPU.Registers(Flag))} ")
            Next Flag

            Return .ToString()
         End With
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure returns the emulated CPU's stack contents.
   Private Function GetStack() As String
      Try
         Dim SS As Integer = CPU.Registers(SegmentRegistersE.SS)
         Dim Stack As New StringBuilder

         With Stack
            For Offset As Integer = &HFFFE% To CPU.Registers(Registers16BitE.BP) Step -&H2%
               Stack.Append($"{Memory.GetWord((SS << &H4%) + Offset):X4}{NewLine}")
            Next Offset

            Return .ToString()
         End With
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure returns a string of the specified length from the specified position in memory.
   Public Function GetString(Segment As Integer, Offset As Integer, Length As Integer) As String
      Try
         Dim StringV As New StringBuilder

         For Position As Integer = &H0% To Length - &H1%
            StringV.Append(ToChar(Memory((((Segment << &H4%) + Offset) + Position) And MemoryClass.ADDRESS_MASK)))
         Next Position

         Return StringV.ToString()
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure returns a null terminated string from the specified position in memory.
   Public Function GetStringZ(Segment As Integer, Offset As Integer) As String
      Try
         Dim Position As Integer = (Segment << &H4%) + Offset
         Dim StringZ As New StringBuilder

         Do Until Memory(Position And MemoryClass.ADDRESS_MASK) = &H0%
            StringZ.Append(ToChar(Memory(Position And MemoryClass.ADDRESS_MASK)))
            Position += &H1%
         Loop

         Return StringZ.ToString()
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure loads the specified binary file into the emulated CPU's memory.
   Private Function LoadBinary(FileName As String, Offset As Integer) As Boolean
      Try
         Dim Binary As New List(Of Byte)(File.ReadAllBytes(FileName))
         Dim Success As Boolean = True

         If Offset + Binary.Count <= Memory.Length Then
            Output.AppendText($"Loading ""{FileName}"" ({Binary.Count:X8} bytes) at address {Offset:X8}.{NewLine}")
            Memory.PutRange(Offset, Binary.ToArray)
         Else
            Output.AppendText($"""{FileName}"" does not fit inside the emulated memory.{NewLine}")
            Success = False
         End If

         Return Success
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return False
   End Function

   'This procedure manages the mouse cursor status.
   Public Sub MouseCursorStatus(Busy As Boolean)
      Try
         Dim Forms As New List(Of Form)(Application.OpenForms.Cast(Of Form)())

         For Each [Form] As Form In Forms
            [Form].Cursor = If(Busy, Cursors.WaitCursor, Cursors.Default)
            Application.DoEvents()
         Next [Form]
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure parses the specified command and returns whether or not a critical error occurred.
   Public Function ParseCommand(Input As String) As Boolean
      Try
         Dim Address As New Integer?
         Dim AH As New Integer?
         Dim Command As String = Nothing
         Dim Count As New Integer?
         Dim ErrorAt As Integer = 0
         Dim FileName As String = Nothing
         Dim Interrupt As New Integer?
         Dim InValue As New Integer
         Dim Is8Bit As New Boolean
         Dim NewValue As New Integer?
         Dim Operands As String = Nothing
         Dim OutValue As New Integer?
         Dim Parsed As New ParsedStr
         Dim Port As New Integer?
         Dim Position As New Integer
         Dim Register As Object = GetRegisterByName(Input.Trim().ToUpper(), Is8Bit)
         Dim Success As Boolean = True
         Dim Value As String = Nothing

         Input = Input.Trim()

         If Not Input = Nothing Then
            Output.AppendText($"{Input}{NewLine}")

            If Not Input.StartsWith(SCRIPT_COMMENT) Then
               Position = Input.IndexOf(" "c)
               If Position < 0 Then
                  Command = Input.ToUpper()
               Else
                  Command = Input.Substring(0, Position).ToUpper()
                  Operands = Input.Substring(Position + 1).Trim()
               End If

               If Register IsNot Nothing Then
                  Output.AppendText($"{Register} = {If(Is8Bit, $"{CPU.Registers(Register):X2}", $"{CPU.Registers(Register):X4}") }{NewLine}")
               ElseIf IS_MEMORY_OPERAND(Input) Then
                  Address = AddressFromOperand(Input)
                  Output.AppendText(If(Address Is Nothing, $"Invalid address.{NewLine}", GetMemoryValue(CInt(Address))))
               Else
                  Select Case Command
                     Case "$"
                        FileName = If(Operands Is Nothing, RequestFileName("Run script.",, SCRIPT_FILTER), Operands)
                        If Not FileName = Nothing Then RunCommandScript(FileName)
                     Case "?"
                        Output.AppendText($"{My.Resources.Help}{NewLine}")
                     Case "ARG"
                        If Not Operands = Nothing Then
                           MSDOS.SetCommandTail(Operands)
                        End If

                        Output.AppendText($"Command tail set to: ""{MSDOS.CommandTail}""{NewLine}")
                     Case "C"
                        Output.Clear()
                     Case "CD"
                        If Operands Is Nothing Then
                           Output.AppendText($"{CurrentDirectory()}{NewLine}")
                        Else
                           CurrentDirectory = Operands
                           MSDOS.UpdateMSDOSPath()
                        End If
                     Case "@CD"
                        With New FolderBrowserDialog()
                           If .ShowDialog = DialogResult.OK Then
                              CurrentDirectory = .SelectedPath
                              MSDOS.UpdateMSDOSPath()
                              Output.AppendText($"{CurrentDirectory()}{NewLine}")
                           End If
                        End With
                     Case "DOSVER"
                        Output.AppendText(If(Operands = Nothing, MSDOS.Version(), MSDOS.Version(DirectCast(Integer.Parse(Operands, NumberStyles.HexNumber), MSDOSClass.VersionsE))))
                     Case "E"
                        If CPU.Clock.Status = TaskStatus.Running Then
                           Output.AppendText("Already executing.")
                        Else
                           CPU.ClockToken = New CancellationTokenSource
                           CPU.Clock = New Task(AddressOf CPU.Execute)
                           CPU.Clock.Start()
                           Output.AppendText("Execution started.")
                        End If
                        Output.AppendText(NewLine)
                     Case "ECXZ"
                        Do Until CPU.Registers(Registers16BitE.CX) = &H0%
                           Application.DoEvents()

                           If Not CPU.ExecuteOpcode() Then
                              CPU.ExecuteInterrupt(OpcodesE.INT, Vector:=INVALID_OPCODE)
                           End If
                        Loop

                        Output.AppendText($"CX = 0{NewLine}")
                     Case "EXE"
                        FileName = If(Operands Is Nothing, RequestFileName("Load Executable.",, EXECUTABLE_FILTER, UseCurrentDiretory:=True), Operands)
                        If Not FileName = Nothing Then Success = MSDOS.LoadMSDOSProgram(FileName)
                     Case "HLT"
                        If Operands Is Nothing Then
                           Output.AppendText($"HLT = {If(CPU.HLTEnabled, "ON", "OFF")}.{NewLine}")
                        Else
                           Select Case Operands.Trim().ToUpper()
                              Case "OFF"
                                 CPU.HLTEnabled = False
                              Case "ON"
                                 CPU.HLTEnabled = True
                              Case Else
                                 Output.AppendText($"Invalid option.{NewLine}")
                           End Select
                        End If
                     Case "IN"
                        Port = GetLiteral(Operands, Is8Bit:=False)
                        If Port Is Nothing Then
                           Output.AppendText($"Invalid I/O port.{NewLine}")
                        Else
                           CPU_ReadIOPort(Port.Value, InValue, Is8Bit:=True)
                           CPU.Registers(SubRegisters8BitE.AH, NewValue:=InValue)
                           Output.AppendText($"AH = {CPU.Registers(SubRegisters8BitE.AH):X2}{NewLine}")
                        End If
                     Case "INT"
                        Parsed.Remainder = Input

                        Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=" "c, Ending:=" "c)
                        Interrupt = GetLiteral(Parsed.Element, Is8Bit:=True)
                        If Interrupt Is Nothing Then
                           Output.AppendText($"Invalid interrupt vector.{NewLine}")
                        Else
                           Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=Nothing, Ending:=Nothing)
                           AH = If(Parsed.Element = Nothing, CPU.Registers(SubRegisters8BitE.AH), GetLiteral(Parsed.Element, Is8Bit:=True))
                           If AH Is Nothing Then
                              Output.AppendText($"Invalid function number.{NewLine}")
                           Else
                              CPU.Registers(SubRegisters8BitE.AH, NewValue:=AH)

                              If CPU.Clock.Status = TaskStatus.Running Then
                                 CPU.ExecuteInterrupt(OpcodesE.INT, Interrupt)
                              Else
                                 CPU_Interrupt(CInt(Interrupt), CInt(AH))
                              End If
                           End If
                        End If
                     Case "INT6"
                        If Operands Is Nothing Then
                           Output.AppendText($"INT6 = {If(CPU.INT6Enabled, "ON", "OFF")}.{NewLine}")
                        Else
                           Select Case Operands.Trim().ToUpper()
                              Case "OFF"
                                 CPU.INT6Enabled = False
                              Case "ON"
                                 CPU.INT6Enabled = True
                              Case Else
                                 Output.AppendText($"Invalid option.{NewLine}")
                           End Select
                        End If
                     Case "IRET"
                        CPU.ExecuteOpcode(OpcodesE.IRET)
                     Case "L"
                        Address = (CPU.Registers(SegmentRegistersE.DS) << &H4%) + (CPU.Registers(Registers16BitE.DI)) And MemoryClass.ADDRESS_MASK
                        FileName = If(Operands Is Nothing, RequestFileName("Load binary."), Operands)
                        If Not FileName = Nothing Then Success = LoadBinary(FileName, CInt(Address))
                     Case "M", "MD", "MT"
                        Parsed.Remainder = Input

                        Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=" "c, Ending:=" "c)
                        Address = AddressFromOperand(Parsed.Element)

                        Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=Nothing, Ending:=Nothing)
                        Count = GetLiteral(Parsed.Element, Is8Bit:=False)

                        If Address Is Nothing Then
                           Output.AppendText($"Invalid or no address specified. CS:IP used instead.{NewLine}")
                           Address = (CPU.Registers(SegmentRegistersE.CS) << &H4%) + CPU.Registers(Registers16BitE.IP) And MemoryClass.ADDRESS_MASK
                        End If

                        Output.AppendText(If(Input.ToUpper().StartsWith("MD"), Disassemble(Memory.AsArray, CInt(Address), Count), GetMemoryDump(AllHexadecimal:=Not Input.ToUpper().StartsWith("MT"), CInt(Address), Count)))
                     Case "MA"
                        Parsed.Remainder = Input
                        Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=" "c, Ending:=" "c)
                        Address = AddressFromOperand(Parsed.Element)

                        If Address Is Nothing Then
                           Output.AppendText($"Invalid or no address specified. CS:IP used instead.{NewLine}")
                           Address = CPU.GET_FLAT_CS_IP()
                        Else
                           CPU.Registers(SegmentRegistersE.CS, NewValue:=((Address And &HF0000%) >> &H4%))
                           CPU.Registers(Registers16BitE.IP, NewValue:=Address And &HFFFF%)
                        End If

                        Assemble(, StartAddress:=Address)
                     Case "MDA"
                        If Operands Is Nothing Then
                           Output.AppendText($"MDA = {If(MCC.IsMDA, "ON", "OFF")}.{NewLine}")
                        Else
                           Select Case Operands.Trim().ToUpper()
                              Case "OFF"
                                 MCC.IsMDA = False
                              Case "ON"
                                 MCC.IsMDA = True
                              Case Else
                                 Output.AppendText($"Invalid option.{NewLine}")
                           End Select
                        End If
                     Case "MF"
                        If Operands IsNot Nothing AndAlso IS_STRING_OPERAND(Operands) Then
                           Operands = Unescape(REMOVE_DELIMITERS(Operands),, ErrorAt)
                           If ErrorAt = 0 Then
                              SearchMemory((From Character In Operands.ToCharArray() Select ToByte(Character)).ToArray())
                           End If
                        ElseIf Operands IsNot Nothing AndAlso IS_VALUES_OPERAND(Operands) Then
                           SearchMemory(ParseValues(REMOVE_DELIMITERS(Operands)))
                        Else
                           SyncLock SYNCHRONIZER
                              CPU_EVENT.Append($"Invalid operand.{NewLine}")
                           End SyncLock
                        End If
                     Case "MS"
                        FileName = If(Operands Is Nothing, RequestFileName("Save memory.", Save:=True), Operands)
                        If Not FileName = Nothing Then
                           File.WriteAllBytes(FileName, Memory.AsArray)
                           Output.AppendText($"Memory saved to ""{FileName}"".{NewLine}")
                           Success = True
                        End If
                     Case "OUT"
                        Parsed.Remainder = Input

                        Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=" "c, Ending:=" "c)
                        Port = GetLiteral(Parsed.Element, Is8Bit:=False)
                        If Port Is Nothing Then
                           Output.AppendText($"Invalid I/O port.{NewLine}")
                        Else
                           Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=Nothing, Ending:=Nothing)
                           OutValue = GetLiteral(Parsed.Element, Is8Bit:=False)
                           If OutValue Is Nothing Then
                              Output.AppendText($"Invalid operand.{NewLine}")
                           Else
                              CPU_WriteIOPort(Port.Value, OutValue.Value, Is8Bit:=(OutValue.Value < &H100%))
                           End If
                        End If
                     Case "Q"
                        Application.Exit()
                     Case "R"
                        Output.AppendText($"{GetRegisterValues()}{NewLine}")
                     Case "RESET"
                        KeyScancode = Nothing
                        LastBIOSKeyCode(, Clear:=True)

                        If PC_Speaker IsNot Nothing Then
                           PC_Speaker.SetFrequency(Nothing)
                           PC_Speaker.Enabled = False
                        End If

                        MCC.HerculesGraphicsOn = False
                        Memory = New MemoryClass
                        MSDOS = New MSDOSClass
                        PIC = New PICClass
                        PIT.HighPrecisionTimer.ClockToken.Cancel()
                        PIT = New PITClass
                        PPI = New PPIClass

                        CPU.ClockToken.Cancel()
                        CPU = New CPU8086Class

                        CursorPositionUpdate()
                        LoadBIOS()
                        MSDOS.LoadMSDOS()
                        Output.AppendText($"CPU reset.{NewLine}")
                     Case "S"
                        CPU.Tracing = False
                        Output.AppendText($"{If(Not CPU.Clock.Status = TaskStatus.Running, "Execution already stopped.", "Execution stopped.")}{NewLine}")
                        CPU.ClockToken.Cancel()

                        If PC_Speaker IsNot Nothing Then
                           PC_Speaker.SetFrequency(Nothing)
                           PC_Speaker.Enabled = False
                        End If
                     Case "SCALING"
                        If Operands Is Nothing Then
                           Output.AppendText($"{MCC.Scaling}{NewLine}")
                        Else
                           If ToInt32(Operands) > 0 Then
                              MCC.Scaling = ToInt32(Operands)
                           Else
                              Output.AppendText($"Invalid parameter.{NewLine}")
                           End If
                        End If
                     Case "SCO"
                        FileName = If(Operands Is Nothing, RequestFileName("Save console output.", Save:=True), Operands)
                        If Not FileName = Nothing Then
                           If Not Path.GetExtension(FileName).ToLower() = ".txt" Then FileName = $"{FileName}.txt"
                           File.WriteAllText(FileName, Output.Text)
                           Output.AppendText($"Console output saved to ""{FileName}"".{NewLine}")
                           Success = True
                        End If
                     Case "SCR"
                        If Operands Is Nothing Then
                           Output.AppendText($"SCR = {If(ScreenWindow.Visible, "ON", "OFF")}.{NewLine}")
                        Else
                           Select Case Operands.Trim().ToUpper()
                              Case "+"
                                 If ScreenWindow.Visible Then ScreenWindow.WindowState = FormWindowState.Normal
                              Case "-"
                                 If ScreenWindow.Visible Then ScreenWindow.WindowState = FormWindowState.Minimized
                              Case "OFF"
                                 ScreenWindow.Close()
                              Case "ON"
                                 ScreenWindow.Show()
                              Case Else
                                 Output.AppendText($"Invalid operand.{NewLine}")
                           End Select
                        End If
                     Case "ST"
                        Output.AppendText(GetStack())
                     Case "T"
                        CPU_Trace()

                        If Not CPU.ExecuteOpcode() Then
                           CPU.ExecuteInterrupt(OpcodesE.INT, Vector:=INVALID_OPCODE)
                        End If

                        CPU_Trace()
                     Case "TE"
                        If Not CPU.Clock.Status = TaskStatus.Running Then
                           SyncLock SYNCHRONIZER
                              CPU_EVENT.Append(NewLine)
                           End SyncLock
                           CPU.Tracing = True
                           CPU.ClockToken = New CancellationTokenSource
                           CPU.Clock = New Task(AddressOf CPU.Execute)
                           CPU.Clock.Start()
                        End If
                     Case "TS"
                        CPU.ClockToken.Cancel()
                        CPU.Tracing = False
                        Output.AppendText($"Tracing {If(CPU.Clock.Status = TaskStatus.Running, "stopped.", "is not active.")}{NewLine}")
                     Case "VOLUME"
                        If Operands Is Nothing Then
                           Output.AppendText($"{PC_Speaker.Volume}{NewLine}")
                        Else
                           PC_Speaker.Volume = ToInt16(Operands)
                        End If
                     Case "WAIT"
                        If CPU.Clock.Status = TaskStatus.Running Then
                           Output.AppendText($"Waiting for CPU to stop...{NewLine}")
                           Do Until CPU.ClockToken.IsCancellationRequested OrElse Application.OpenForms.Count = 0
                              Application.DoEvents()
                           Loop
                        Else
                           Output.AppendText($"The CPU is not active.{NewLine}")
                        End If
                     Case Else
                        If Input.Contains(ASSIGNMENT_OPERATOR) Then
                           If Input.StartsWith(MEMORY_OPERAND_START) AndAlso Input.Contains(MEMORY_OPERAND_END) Then
                              Parsed.Remainder = Input
                              Parsed = ParseElement(Parsed.Remainder.Trim(), Start:=Nothing, Ending:=ASSIGNMENT_OPERATOR)
                              Address = AddressFromOperand(Parsed.Element.Trim())

                              If Address Is Nothing Then
                                 Output.AppendText($"Invalid address.{NewLine}")
                              Else
                                 Value = GET_OPERAND(Input).Trim()

                                 If IS_STRING_OPERAND(Value) Then
                                    Value = Unescape(REMOVE_DELIMITERS(Value),, ErrorAt)
                                    If ErrorAt = 0 Then
                                       Output.AppendText($"Finished writing string at 0x{WriteStringToMemory(Value, CInt(Address)):X8}.{NewLine}")
                                    End If
                                 ElseIf IS_VALUES_OPERAND(Value) Then
                                    Output.AppendText($"Finished writing values at 0x{WriteBytesToMemory(ParseValues(REMOVE_DELIMITERS(Value)), CInt(Address)):X8}.{NewLine}")
                                 Else
                                    NewValue = GetLiteral(Value, Is8Bit:=False)
                                    If NewValue Is Nothing Then
                                       Output.AppendText($"Invalid parameter.{NewLine}")
                                    Else
                                       WriteValueToMemory(CInt(NewValue), CInt(Address), (CInt(NewValue) < &H100%))
                                    End If
                                 End If
                              End If
                           Else
                              Register = GetRegisterByName(Input.ToUpper().Substring(0, Input.IndexOf(ASSIGNMENT_OPERATOR)).Trim(), Is8Bit)
                              Value = GET_OPERAND(Input).Trim()
                              If Register Is Nothing Then
                                 Output.AppendText($"Invalid register.{NewLine}")
                              Else
                                 NewValue = GetLiteral(Value, Is8Bit)
                                 If NewValue Is Nothing Then
                                    Output.AppendText($"Invalid parameter.{NewLine}")
                                 Else
                                    CPU.Registers(Register, NewValue:=NewValue)
                                 End If
                              End If
                           End If
                        Else
                           Output.AppendText($"Error.{NewLine}")
                        End If
                  End Select
               End If
            End If

            If ErrorAt > 0 Then
               Output.AppendText($"Invalid escape sequence at: {ErrorAt}.{NewLine}")
            End If

         End If

         Return Success
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return False
   End Function

   'This procedure extracts an element from the specified text and returns the result.
   Private Function ParseElement(Text As String, Start As String, Ending As String) As ParsedStr
      Try
         Dim Position As Integer = If(Start = Nothing, 0, Text.IndexOf(Start) + Start.Length)
         Dim NextPosition As Integer = If(Ending = Nothing, Text.Length, Text.IndexOf(Ending, Position + 1))

         If Position < 0 Then Position = 0
         If NextPosition < 0 Then NextPosition = Text.Length

         Return New ParsedStr With {.Element = Text.Substring(Position, NextPosition - Position), .Remainder = If(NextPosition >= Text.Length, "", Text.Substring(NextPosition + 1))}
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return New ParsedStr With {.Remainder = ""}
   End Function

   'This procedure parses the specified values and returns them as bytes.
   Private Function ParseValues(Values As String) As Byte()
      Try
         Dim Bytes As New List(Of Byte)
         Dim Character As New Char
         Dim InCharacterLiteral As Boolean = False
         Dim NewValue As String = Nothing
         Dim Position As Integer = 0
         Dim Value As New Integer?

         Values = $"{Values} "
         Do Until Values.Trim() = Nothing
            Character = Values.Chars(Position)
            If Character = " "c Then
               NewValue = Values.Substring(0, Position).Trim()
               Value = GetLiteral(NewValue, Is8Bit:=False)
               If Value Is Nothing Then
                  Output.AppendText($"Invalid value: ""{NewValue}"".{NewLine}")
                  Exit Do
               Else
                  Values = $"{Values.Substring(Position).Trim()} "
                  Position = 0
                  If CInt(Value) < &H100% Then
                     Bytes.Add(ToByte(Value))
                  Else
                     Bytes.AddRange({ToByte(Value >> &H8%), ToByte(Value And &HFF%)})
                  End If
               End If
            Else
               Position += 1
            End If
         Loop

         Return Bytes.ToArray()
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return {}
   End Function

   'This procedure writes the specified dword to the specified address.
   Public Sub PutDWord(Address As Integer, DWord As Long)
      Try
         Dim Offset As Integer = Address And &HFFFF%
         Dim Segment As Integer = Address And &HF0000%

         Memory(Segment + Offset) = CByte(DWord And &HFF%)
         Memory(Segment + ((Offset + &H1%) And &HFFFF%)) = CByte((DWord And &HFF00%) >> &H8%)
         Memory(Segment + ((Offset + &H2%) And &HFFFF%)) = CByte((DWord And &HFF0000%) >> &H10%)
         Memory(Segment + ((Offset + &H3%) And &HFFFF%)) = CByte((DWord And &HFF000000%) >> &H18%)
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure removes the specified characters from the specified text.
   Public Sub RemoveCharacters(ByRef Text As String, Characters As String)
      Try
         For Each Character As Char In Characters
            Text = Text.Replace(Character, "")
         Next Character
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure displays a file dialog requesting the user to specify a file and returns the user's selection.
   Private Function RequestFileName(Title As String, Optional Save As Boolean = False, Optional Filter As String = Nothing, Optional UseCurrentDiretory As Boolean = False) As String
      Try
         If Save Then
            With New SaveFileDialog With {.Filter = Filter, .Title = Title}
               If UseCurrentDiretory Then .InitialDirectory = CurrentDirectory()
               If .ShowDialog() = DialogResult.OK Then Return .FileName
            End With
         Else
            With New OpenFileDialog With {.Filter = Filter, .Title = Title}
               If UseCurrentDiretory Then .InitialDirectory = CurrentDirectory()
               If .ShowDialog() = DialogResult.OK Then Return .FileName
            End With
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure runs the commands in the specified script file.
   Public Sub RunCommandScript(FileName As String)
      Try
         Dim PreviousPath As String = Directory.GetCurrentDirectory()
         Dim ResetPath As Boolean = True
         Dim Script As New List(Of String)(File.ReadAllLines(FileName))
         Dim ScriptLine As Integer = -1

         For Line As Integer = 0 To Script.Count - 1
            If Not Script(Line).Trim().StartsWith(SCRIPT_COMMENT) Then
               If (Script(Line).Trim().ToUpper() = SCRIPT_HEADER) Then
                  ScriptLine = Line
               End If
               Exit For
            End If
         Next Line

         If ScriptLine >= 0 Then
            Output.AppendText($"Running script ""{FileName}"".{NewLine}")
            Script.RemoveAt(ScriptLine)
            Directory.SetCurrentDirectory(Path.GetDirectoryName(FileName))
            For Each Line As String In Script
               If AssemblyModeOn Then
                  Assemble(Line)
               Else
                  If Line.Trim().ToUpper().StartsWith("CD") Then ResetPath = False
                  If Not ParseCommand(Line) Then Exit For
               End If
            Next Line
            If ResetPath Then Directory.SetCurrentDirectory(PreviousPath)
         Else
            Output.AppendText($"Invalid script file.{NewLine}")
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure refreshes the screen's output.
   Private Sub ScreenRefresh_Tick(sender As Object, e As EventArgs) Handles ScreenRefresh.Tick
      Try
         Dim AdapterVideoMode As VideoModesE = VideoAdapterToVideoMode()
         Dim MemoryVideoMode As VideoModesE = DirectCast(Memory(AddressesE.VideoMode), VideoModesE)

         If VideoModesEquivalent(MCC.CurrentVideoMode, MemoryVideoMode) Then
            If ScreenWindow.Visible Then
               ScreenWindow.ScreenBox.Invalidate()
            End If
         Else
            MCC.CurrentVideoMode = MemoryVideoMode
            SwitchVideoAdapter()
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure searches the memory for the specified values or string.
   Private Sub SearchMemory(Bytes() As Byte)
      Try
         Dim Found As Boolean = False
         Dim NextOffset As New Integer

         StopSearch = False

         NextOffset = FindBytes(Memory.AsArray, Bytes)

         If NextOffset >= 0 Then
            Output.AppendText($"Found at:{NewLine}")
            Found = True
         End If

         Do While NextOffset >= 0 AndAlso Application.OpenForms.Count > 0 AndAlso Not StopSearch
            Output.AppendText($"{NextOffset:X8}{NewLine}")
            Application.DoEvents()
            NextOffset = FindBytes(Memory.AsArray, Bytes, NextOffset + Bytes.Length)
         Loop

         If Not Found Then
            Output.AppendText($"Not found.{NewLine}")
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure switches to a video adapter based on the current screen mode.
   Public Sub SwitchVideoAdapter()
      Try
         Dim PreviousAdapter As VideoAdapterClass = VideoAdapter

         If MCC.IsMDA Then
            Select Case MCC.CurrentVideoMode
               Case VideoModesE.Text80x25Mono_Hercules
                  If MCC.HerculesGraphicsOn Then
                     VideoAdapter = New HerculesClass
                  Else
                     VideoAdapter = New Text80x25MonoClass
                  End If
            End Select
         Else
            Select Case MCC.CurrentVideoMode
               Case VideoModesE.CGA320x200A, VideoModesE.CGA320x200B
                  VideoAdapter = New CGA320x200Class
               Case VideoModesE.CGA640x200
                  VideoAdapter = New CGA640x200Class
               Case VideoModesE.EGA320x200
                  VideoAdapter = New EGA320x200Class
               Case VideoModesE.Text80x25Color, VideoModesE.Text80x25Gray
                  VideoAdapter = New Text80x25ColorClass
               Case VideoModesE.VGA320x200
                  VideoAdapter = New VGA320x200Class
               Case Else
                  VideoAdapter = PreviousAdapter
            End Select
         End If

         If VideoAdapter IsNot Nothing Then
            VideoAdapter.Initialize()
         End If

         If ScreenWindow.Visible Then
            If VideoAdapter IsNot Nothing Then
               ScreenWindow.ClientSize = VideoAdapter.Resolution
               ScreenWindow.BackgroundImage = New Bitmap(ScreenWindow.ClientSize.Width, ScreenWindow.ClientSize.Height)
            End If
            ScreenWindow.Invalidate()
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub

   'This procedure converts any escape sequences in the specified text to characters and returns the result.
   Private Function Unescape(Text As String, Optional EscapeCharacter As Char = "/"c, Optional ByRef ErrorAt As Integer = 0) As String
      Try
         Dim Character As New Char
         Dim CharacterCode As New Integer
         Dim Index As Integer = 0
         Dim NextCharacter As New Char
         Dim Unescaped As New StringBuilder

         ErrorAt = 0

         Do Until Index >= Text.Length OrElse ErrorAt > 0
            Character = Text.Chars(Index)
            If Index < Text.Length - 1 Then NextCharacter = Text.Chars(Index + 1) Else NextCharacter = Nothing

            If Character = EscapeCharacter Then
               If NextCharacter = EscapeCharacter Then
                  Unescaped.Append(Character)
                  Index += 1
               Else
                  If NextCharacter = Nothing Then
                     ErrorAt = Index + 1
                  Else
                     If Index < Text.Length - 2 AndAlso Integer.TryParse(Text.Substring(Index + 1, 2), NumberStyles.HexNumber, Nothing, CharacterCode) Then
                        Unescaped.Append(ToChar(CharacterCode))
                        Index += 2
                     Else
                        ErrorAt = Index + 1
                     End If
                  End If
               End If
            Else
               Unescaped.Append(Character)
            End If
            Index += 1
         Loop

         Return Unescaped.ToString()
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure returns the appropriate video mode for the current video adapter.
   Public Function VideoAdapterToVideoMode() As VideoModesE
      Try
         Dim VideoMode As VideoModesE = VideoModesE.None

         Select Case True
            Case TypeOf VideoAdapter Is CGA320x200Class
               VideoMode = VideoModesE.CGA320x200A
            Case TypeOf VideoAdapter Is CGA640x200Class
               VideoMode = VideoModesE.CGA640x200
            Case TypeOf VideoAdapter Is EGA320x200Class
               VideoMode = VideoModesE.EGA320x200
            Case TypeOf VideoAdapter Is HerculesClass
               VideoMode = VideoModesE.Text80x25Mono_Hercules
            Case TypeOf VideoAdapter Is Text80x25ColorClass
               VideoMode = VideoModesE.Text80x25Color
            Case TypeOf VideoAdapter Is Text80x25MonoClass
               VideoMode = VideoModesE.Text80x25Mono_Hercules
            Case TypeOf VideoAdapter Is VGA320x200Class
               VideoMode = VideoModesE.VGA320x200
         End Select

         Return VideoMode
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure returns whether the specified video modes are equivalant.
   Private Function VideoModesEquivalent(VideoMode1 As VideoModesE, Videomode2 As VideoModesE) As Boolean
      Try
         Dim Equivalent As Boolean = False

         Select Case VideoMode1
            Case VideoModesE.CGA320x200A, VideoModesE.CGA320x200B
               Equivalent = (Videomode2 = VideoModesE.CGA320x200A OrElse Videomode2 = VideoModesE.CGA320x200B)
            Case VideoModesE.Text40x25Color, VideoModesE.Text40x25Mono
               Equivalent = (Videomode2 = VideoModesE.Text40x25Color OrElse Videomode2 = VideoModesE.Text40x25Mono)
            Case VideoModesE.Text80x25Color, VideoModesE.Text80x25Gray
               Equivalent = (Videomode2 = VideoModesE.Text80x25Color OrElse Videomode2 = VideoModesE.Text80x25Gray)
            Case Else
               Equivalent = (VideoMode1 = Videomode2)
         End Select

         Return Equivalent
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure writes the specified bytes to memory at the specified address and returns the last address written to.
   Public Function WriteBytesToMemory(Bytes() As Byte, Address As Integer) As Integer
      Try
         Memory.PutRange(Address, Bytes)

         Return Address + Bytes.Count
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure writes the specified string to memory at the specified address and returns the last address written to.
   Public Function WriteStringToMemory([String] As String, Address As Integer) As Integer
      Try
         For Each Character As Char In [String].ToCharArray()
            Memory(Address) = ToByte(Character)
            Address += &H1%
         Next Character

         Return Address
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try

      Return Nothing
   End Function

   'This procedure writes the specified value to memory.
   Private Sub WriteValueToMemory(NewValue As Integer, Address As Integer, Is8Bit As Boolean)
      Try
         If Is8Bit Then
            Memory(Address) = CByte(NewValue And &HFF%)
         Else
            Memory.PutWord(Address, Word:=NewValue)
         End If
      Catch ExceptionO As Exception
         DisplayException(ExceptionO.Message)
      End Try
   End Sub
End Module
