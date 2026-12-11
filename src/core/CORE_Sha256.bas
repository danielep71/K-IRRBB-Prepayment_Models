Attribute VB_Name = "CORE_Sha256"

Option Explicit
Option Private Module

'
'------------------------------------------------------------------------------
' MODULE: CORE_Sha256
'------------------------------------------------------------------------------
' PURPOSE
'   SHA-256 (FIPS 180-4, sections 4.1.2, 4.2.2, 5.1.1, 6.2) of a byte array,
'   for the SHA-256 fingerprint of each input file in the lineage of
'   docs/methodology/DATA_CONTRACT.md
'
' WHY THIS EXISTS
'   Written from the standard; pure VBA, no operating-system or COM call
'   (decision of 2026-10-28, #42)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - CORE_Sha256Hex returns the SHA-256 of a byte array as hex text
'   - The powers of two and the round constants are prepared on first use
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None. Arrays and scalars only; no workbook, UI, file or COM access
'
' NOTES
'   None
'
' ARITHMETIC
'   A 32-bit word is held in a Long with its bit pattern; And, Or, Xor and Not
'   are bitwise on Long. Addition modulo 2^32 adds the 16-bit halves
'   separately, and the shifts mask before they multiply or divide, so no
'   intermediate value overflows a Long. Only the bit length of the message
'   uses a Double, which is exact below 2^53
'
' PERFORMANCE
'   Not measured in Excel
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mPow(0 To 30)       As Long         'Powers of two, 2^0 to 2^30
    Private mK(0 To 63)         As Long         'Round constants of section 4.2.2
    Private mReady              As Boolean      'True once mPow and mK are prepared


'
'------------------------------------------------------------------------------
'
'                                    DIGEST
'
'------------------------------------------------------------------------------
'

Public Function CORE_Sha256Hex(ByRef Data() As Byte, ByVal Length As Long) As String

'
'------------------------------------------------------------------------------
'                         COMPUTE THE SHA-256 OF BYTES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the SHA-256 of the first Length bytes of Data
'
' WHY THIS EXISTS
'   The lineage of each input file records its SHA-256 fingerprint
'
' INPUTS
'   Data
'     0-based array of the bytes of the message
'
'   Length
'     Number of bytes of Data to hash
'
' RETURNS
'   The digest as 64 lower-case hex characters
'
' BEHAVIOR
'   Pads the message (5.1.1), sets the initial hash value (5.3.3), then
'   processes each 64-byte block (6.2) and writes the eight words of the
'   hash in hex
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Prepare, Word, Add2, Add4, BigSigma0, BigSigma1, SmallSigma0,
'   SmallSigma1
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Sha256.CORE_Sha256Hex"

    Dim Block()         As Byte         'Padded message
    Dim Total           As Long         'Length of the padded message in bytes
    Dim I               As Long         'Byte or word position
    Dim Bits            As Double       'Bit length of the message, consumed byte by byte
    Dim H(0 To 7)       As Long         'Hash value
    Dim W(0 To 63)      As Long         'Message schedule
    Dim A               As Long         'Working variable a
    Dim B               As Long         'Working variable b
    Dim C               As Long         'Working variable c
    Dim D               As Long         'Working variable d
    Dim E               As Long         'Working variable e
    Dim F               As Long         'Working variable f
    Dim G               As Long         'Working variable g
    Dim HH              As Long         'Working variable h
    Dim T1              As Long         'Temporary word T1
    Dim T2              As Long         'Temporary word T2
    Dim Offset          As Long         'First byte of the current block
    Dim J               As Long         'Word or round index

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Prepare the powers of two and the round constants once
        If Not mReady Then Prepare

'------------------------------------------------------------------------------
' PAD MESSAGE
'------------------------------------------------------------------------------
    'Padding (5.1.1): 0x80, zeros, then the bit length as 64-bit big endian.
        Total = ((Length + 8) \ 64 + 1) * 64
        ReDim Block(0 To Total - 1)
        For I = 0 To Length - 1
            Block(I) = Data(I)
        Next I
        Block(Length) = &H80
    'Write the bit length in the last eight bytes, lowest byte last
        Bits = CDbl(Length) * 8#
        For I = 0 To 7
            Block(Total - 1 - I) = CByte(Bits - Int(Bits / 256#) * 256#)
            Bits = Int(Bits / 256#)
        Next I

'------------------------------------------------------------------------------
' SET INITIAL HASH
'------------------------------------------------------------------------------
    'Initial hash value (5.3.3).
        H(0) = &H6A09E667
        H(1) = &HBB67AE85
        H(2) = &H3C6EF372
        H(3) = &HA54FF53A
        H(4) = &H510E527F
        H(5) = &H9B05688C
        H(6) = &H1F83D9AB
        H(7) = &H5BE0CD19

'------------------------------------------------------------------------------
' PROCESS BLOCKS
'------------------------------------------------------------------------------
    'Process each 64-byte block (6.2)
        For Offset = 0 To Total - 1 Step 64
            'Prepare the message schedule
            For J = 0 To 15
                W(J) = Word(Block, Offset + 4 * J)
            Next J
            For J = 16 To 63
                W(J) = Add4(SmallSigma1(W(J - 2)), W(J - 7), SmallSigma0(W(J - 15)), W(J - 16))
            Next J
            'Load the working variables
            A = H(0)
            B = H(1)
            C = H(2)
            D = H(3)
            E = H(4)
            F = H(5)
            G = H(6)
            HH = H(7)
            'Run the 64 rounds
            For J = 0 To 63
                T1 = Add4(HH, BigSigma1(E), (E And F) Xor ((Not E) And G), Add2(mK(J), W(J)))
                T2 = Add2(BigSigma0(A), (A And B) Xor (A And C) Xor (B And C))
                HH = G
                G = F
                F = E
                E = Add2(D, T1)
                D = C
                C = B
                B = A
                A = Add2(T1, T2)
            Next J
            'Add the working variables to the hash value
            H(0) = Add2(H(0), A)
            H(1) = Add2(H(1), B)
            H(2) = Add2(H(2), C)
            H(3) = Add2(H(3), D)
            H(4) = Add2(H(4), E)
            H(5) = Add2(H(5), F)
            H(6) = Add2(H(6), G)
            H(7) = Add2(H(7), HH)
        Next Offset

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Write each word as eight lower-case hex characters
        For I = 0 To 7
            CORE_Sha256Hex = CORE_Sha256Hex & LCase$(Right$("0000000" & Hex$(H(I)), 8))
        Next I

End Function

'
'------------------------------------------------------------------------------
'
'                          FUNCTIONS OF SECTION 4.1.2
'
'------------------------------------------------------------------------------
'

Private Function BigSigma0(ByVal X As Long) As Long

'
'------------------------------------------------------------------------------
'                             COMPUTE BIG SIGMA 0
'------------------------------------------------------------------------------
' PURPOSE
'   Returns ROTR 2 xor ROTR 13 xor ROTR 22 of X (section 4.1.2)
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Combine the three rotations
        BigSigma0 = Rotr(X, 2) Xor Rotr(X, 13) Xor Rotr(X, 22)

End Function

Private Function BigSigma1(ByVal X As Long) As Long

'
'------------------------------------------------------------------------------
'                             COMPUTE BIG SIGMA 1
'------------------------------------------------------------------------------
' PURPOSE
'   Returns ROTR 6 xor ROTR 11 xor ROTR 25 of X (section 4.1.2)
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Combine the three rotations
        BigSigma1 = Rotr(X, 6) Xor Rotr(X, 11) Xor Rotr(X, 25)

End Function

Private Function SmallSigma0(ByVal X As Long) As Long

'
'------------------------------------------------------------------------------
'                            COMPUTE SMALL SIGMA 0
'------------------------------------------------------------------------------
' PURPOSE
'   Returns ROTR 7 xor ROTR 18 xor SHR 3 of X (section 4.1.2)
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Combine the two rotations and the shift
        SmallSigma0 = Rotr(X, 7) Xor Rotr(X, 18) Xor Shr(X, 3)

End Function

Private Function SmallSigma1(ByVal X As Long) As Long

'
'------------------------------------------------------------------------------
'                            COMPUTE SMALL SIGMA 1
'------------------------------------------------------------------------------
' PURPOSE
'   Returns ROTR 17 xor ROTR 19 xor SHR 10 of X (section 4.1.2)
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Combine the two rotations and the shift
        SmallSigma1 = Rotr(X, 17) Xor Rotr(X, 19) Xor Shr(X, 10)

End Function

'
'------------------------------------------------------------------------------
'
'                     32-BIT WORD ARITHMETIC, ON LONG ONLY
'
'------------------------------------------------------------------------------
'

Private Function Add2(ByVal X As Long, ByVal Y As Long) As Long

'
'------------------------------------------------------------------------------
'                                ADD TWO WORDS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns X + Y modulo 2^32
'
' NOTES
'   Adds the 16-bit halves separately so no Long overflows
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Lo      As Long     'Sum of the low halves
    Dim Hi      As Long     'Sum of the high halves, with the carry

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'X + Y modulo 2^32: add the 16-bit halves separately so no Long overflows.
        Lo = (X And &HFFFF&) + (Y And &HFFFF&)
        Hi = High16(X) + High16(Y) + (Lo \ &H10000)
        Add2 = Join16(Hi, Lo)

End Function

Private Function Add4(ByVal X As Long, ByVal Y As Long, ByVal Z As Long, ByVal V As Long) As Long

'
'------------------------------------------------------------------------------
'                                ADD FOUR WORDS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns X + Y + Z + V modulo 2^32
'
' NOTES
'   Adds the 16-bit halves separately so no Long overflows
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Lo      As Long     'Sum of the low halves
    Dim Hi      As Long     'Sum of the high halves, with the carry

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Add the low halves, then the high halves with the carry, and join them
        Lo = (X And &HFFFF&) + (Y And &HFFFF&) + (Z And &HFFFF&) + (V And &HFFFF&)
        Hi = High16(X) + High16(Y) + High16(Z) + High16(V) + (Lo \ &H10000)
        Add4 = Join16(Hi, Lo)

End Function

Private Function High16(ByVal X As Long) As Long

'
'------------------------------------------------------------------------------
'                         READ THE HIGH HALF OF A WORD
'------------------------------------------------------------------------------
' PURPOSE
'   Returns bits 16 to 31 of X as a value in 0 to 65535
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Shift bits 16 to 30 down, then add the sign bit as bit 15
        High16 = (X And &H7FFF0000) \ &H10000
        If X < 0 Then High16 = High16 Or &H8000&

End Function

Private Function Join16(ByVal Hi As Long, ByVal Lo As Long) As Long

'
'------------------------------------------------------------------------------
'                         JOIN TWO HALVES INTO A WORD
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the word whose high half is Hi mod 2^16 and low half is Lo mod
'   2^16
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Shift bits 0 to 14 of Hi up, then set the sign bit from bit 15
        Join16 = ((Hi And &H7FFF&) * &H10000) Or (Lo And &HFFFF&)
        If (Hi And &H8000&) <> 0 Then Join16 = Join16 Or &H80000000

End Function

Private Function Shr(ByVal X As Long, ByVal N As Long) As Long

'
'------------------------------------------------------------------------------
'                              SHIFT A WORD RIGHT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the logical right shift of X by N in 1 to 31
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Divide a positive word; for a negative one, clear the sign bit first and
    'set it again at bit 31 - N
        If X >= 0 Then
            Shr = X \ mPow(N)
        Else
            Shr = ((X And &H7FFFFFFF) \ mPow(N)) Or mPow(31 - N)
        End If

End Function

Private Function Rotr(ByVal X As Long, ByVal N As Long) As Long

'
'------------------------------------------------------------------------------
'                             ROTATE A WORD RIGHT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the right rotation of X by N in 2 to 31
'
' NOTES
'   In one procedure for speed: bits N to 30 move down by N, bits 0 to
'   N - 2 move up by 32 - N, and the sign bit and bit N - 1 land on bits
'   31 - N and 31
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Move bits N to 30 down and bits 0 to N - 2 up
        Rotr = ((X And &H7FFFFFFF) \ mPow(N)) Or ((X And (mPow(N - 1) - 1)) * mPow(32 - N))
    'Place the sign bit on bit 31 - N and bit N - 1 on bit 31
        If X < 0 Then Rotr = Rotr Or mPow(31 - N)
        If (X And mPow(N - 1)) <> 0 Then Rotr = Rotr Or &H80000000

End Function

Private Function Word(ByRef Block() As Byte, ByVal At As Long) As Long

'
'------------------------------------------------------------------------------
'                            READ A BIG-ENDIAN WORD
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the big-endian 32-bit word at byte offset At
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPUTE
'------------------------------------------------------------------------------
    'Join the two high bytes and the two low bytes
        Word = Join16(Block(At) * &H100& + Block(At + 1), Block(At + 2) * &H100& + Block(At + 3))

End Function

Private Sub Prepare()

'
'------------------------------------------------------------------------------
'                            PREPARE THE CONSTANTS
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the powers of two and the 64 round constants of section 4.2.2
'
' WHY THIS EXISTS
'   The shifts divide and multiply by powers of two, and every block uses
'   the round constants; both are computed once per session
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Fills mPow with 2^0 to 2^30 and mK with the round constants, then sets
'   mReady
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-10-28
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "CORE_Sha256.Prepare"

    Dim I       As Long         'Power or constant index
    Dim K       As Variant      'Round constants as an array

'------------------------------------------------------------------------------
' FILL POWERS OF TWO
'------------------------------------------------------------------------------
    'Double the previous power
        mPow(0) = 1
        For I = 1 To 30
            mPow(I) = mPow(I - 1) * 2
        Next I

'------------------------------------------------------------------------------
' FILL ROUND CONSTANTS
'------------------------------------------------------------------------------
    'Copy the 64 round constants of section 4.2.2
        K = Array(&H428A2F98, &H71374491, &HB5C0FBCF, &HE9B5DBA5, &H3956C25B, &H59F111F1, &H923F82A4, &HAB1C5ED5, _
            &HD807AA98, &H12835B01, &H243185BE, &H550C7DC3, &H72BE5D74, &H80DEB1FE, &H9BDC06A7, &HC19BF174, _
            &HE49B69C1, &HEFBE4786, &HFC19DC6, &H240CA1CC, &H2DE92C6F, &H4A7484AA, &H5CB0A9DC, &H76F988DA, _
            &H983E5152, &HA831C66D, &HB00327C8, &HBF597FC7, &HC6E00BF3, &HD5A79147, &H6CA6351, &H14292967, _
            &H27B70A85, &H2E1B2138, &H4D2C6DFC, &H53380D13, &H650A7354, &H766A0ABB, &H81C2C92E, &H92722C85, _
            &HA2BFE8A1, &HA81A664B, &HC24B8B70, &HC76C51A3, &HD192E819, &HD6990624, &HF40E3585, &H106AA070, _
            &H19A4C116, &H1E376C08, &H2748774C, &H34B0BCB5, &H391C0CB3, &H4ED8AA4A, &H5B9CCA4F, &H682E6FF3, _
            &H748F82EE, &H78A5636F, &H84C87814, &H8CC70208, &H90BEFFFA, &HA4506CEB, &HBEF9A3F7, &HC67178F2)
        For I = 0 To 63
            mK(I) = K(I)
        Next I
    'Mark the constants ready
        mReady = True

End Sub
