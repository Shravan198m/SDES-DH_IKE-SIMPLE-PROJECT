# =====================================================================
# S-DES (Simplified Data Encryption Standard) Implementation
# Test Data: Key = 1010000010, Plaintext = 11010110
# =====================================================================

import argparse
import re
# S-DES (Simplified Data Encryption Standard) Implementation
# Test Data: Key = 1010000010, Plaintext = 11010110
# =====================================================================

# -----------------------------------------------------------------------
# PERMUTATION TABLES (Standard S-DES definitions)
# -----------------------------------------------------------------------
IP   = [2, 6, 3, 1, 4, 8, 5, 7]   # Initial Permutation
IP_INV = [4, 1, 3, 5, 7, 2, 8, 6]  # Inverse Initial Permutation
EP   = [4, 1, 2, 3, 2, 3, 4, 1]   # Expansion Permutation
P10  = [3, 5, 2, 7, 4, 10, 1, 9, 8, 6]  # P10 for key generation
P8   = [6, 3, 7, 4, 8, 5, 10, 9]  # P8 for subkey selection
P4   = [2, 4, 3, 1]               # P4 permutation

# S-Box S0 (4x4 lookup table)
S0 = [[1, 0, 3, 2],
       [3, 2, 1, 0],
       [0, 2, 1, 3],
       [3, 1, 3, 2]]

# S-Box S1 (4x4 lookup table)
S1 = [[0, 1, 2, 3],
       [2, 0, 1, 3],
       [3, 0, 1, 0],
       [2, 1, 0, 3]]

# -----------------------------------------------------------------------
# HELPER FUNCTIONS
# -----------------------------------------------------------------------

def permute(bits, table):
    """
    Apply a permutation table to a list of bits.
    'table' uses 1-based indexing (standard cryptography convention).
    """
    return [bits[i - 1] for i in table]


def xor(bits1, bits2):
    """XOR two equal-length bit lists element by element."""
    return [b1 ^ b2 for b1, b2 in zip(bits1, bits2)]


def left_shift(bits, n):
    """
    Circular left shift of a bit list by n positions.
    Example: [1,0,0,1,1] shifted by 1 -> [0,0,1,1,1]
    """
    return bits[n:] + bits[:n]


def str_to_bits(s):
    """Convert a binary string like '10110101' to list [1,0,1,1,0,1,0,1]."""
    return [int(b) for b in s]


def bits_to_str(bits):
    """Convert bit list [1,0,1,1,0,1,0,1] to string '10110101'."""
    return ''.join(str(b) for b in bits)


def validate_binary_input(value, expected_length, label):
    """Validate that a value is a binary string with the expected length."""
    if not re.fullmatch(r'[01]{' + str(expected_length) + r'}', value):
        raise ValueError(f'{label} must be exactly {expected_length} bits long and contain only 0 or 1.')
    return value


# -----------------------------------------------------------------------
# KEY GENERATION
# -----------------------------------------------------------------------

def generate_keys(key_str):
    """
    Generate two 8-bit subkeys K1 and K2 from a 10-bit key string.
    Steps:
      1. Convert string to bits
      2. Apply P10 permutation
      3. Split into two 5-bit halves
      4. Left shift each half by 1 (LS-1)
      5. Apply P8 -> K1
      6. Left shift each half by 2 more (LS-2, total 3)
      7. Apply P8 -> K2
    """
    key = str_to_bits(key_str)
    print(f'  Original Key     : {bits_to_str(key)}')

    # Step 1: P10
    after_p10 = permute(key, P10)
    print(f'  After P10        : {bits_to_str(after_p10)}')

    # Step 2: Split and LS-1
    left  = after_p10[:5]
    right = after_p10[5:]
    left  = left_shift(left, 1)
    right = left_shift(right, 1)
    after_ls1 = left + right
    print(f'  After LS-1       : {bits_to_str(after_ls1)}')

    # Step 3: P8 -> K1
    K1 = permute(after_ls1, P8)
    print(f'  K1               : {bits_to_str(K1)}')

    # Step 4: LS-2 (shift by 2 more positions)
    left  = left_shift(left, 2)
    right = left_shift(right, 2)
    after_ls2 = left + right
    print(f'  After LS-2       : {bits_to_str(after_ls2)}')

    # Step 5: P8 -> K2
    K2 = permute(after_ls2, P8)
    print(f'  K2               : {bits_to_str(K2)}')

    return K1, K2


# -----------------------------------------------------------------------
# S-BOX LOOKUP
# -----------------------------------------------------------------------

def sbox_lookup(bits_4, sbox):
    """
    Perform S-Box substitution on 4-bit input.
    Row  = bits[0] and bits[3] (first and last bit)
    Col  = bits[1] and bits[2] (middle two bits)
    Returns 2-bit output as list.
    """
    row = bits_4[0] * 2 + bits_4[3]   # binary to decimal
    col = bits_4[1] * 2 + bits_4[2]   # binary to decimal
    val = sbox[row][col]
    # Convert decimal (0-3) back to 2 bits
    return [(val >> 1) & 1, val & 1]


# -----------------------------------------------------------------------
# FK FUNCTION (ROUND FUNCTION)
# -----------------------------------------------------------------------

def fk(bits_8, subkey):
    """
    The core round function fk.
    Takes 8-bit input and 8-bit subkey.
    Steps:
      1. Split into L (left 4) and R (right 4)
      2. Expand R using EP (4 -> 8 bits)
      3. XOR expanded R with subkey
      4. Split XOR result: left 4 to S0, right 4 to S1
      5. S-Box substitution -> 2+2 = 4 bits
      6. Apply P4 permutation
      7. XOR P4 output with L
      8. Return (new_L + R) as 8-bit output
    """
    L = bits_8[:4]
    R = bits_8[4:]

    # Expansion Permutation: 4 bits -> 8 bits
    ep_r = permute(R, EP)

    # XOR with subkey
    xor_result = xor(ep_r, subkey)

    # Split and apply S-boxes
    s0_out = sbox_lookup(xor_result[:4], S0)
    s1_out = sbox_lookup(xor_result[4:], S1)

    # Combine S-Box outputs and apply P4
    p4_out = permute(s0_out + s1_out, P4)

    # XOR with left half
    new_L = xor(p4_out, L)

    return new_L + R


# -----------------------------------------------------------------------
# ENCRYPTION
# -----------------------------------------------------------------------

def encrypt(plaintext_str, key_str, verbose=True):
    """
    Encrypt 8-bit plaintext using 10-bit key.
    Steps: IP -> fk(K1) -> SW -> fk(K2) -> IP_INV
    """
    if verbose:
        print('\n' + '='*55)
        print('ENCRYPTION')
        print('='*55)
        print(f'  Plaintext        : {plaintext_str}')

    K1, K2 = generate_keys(key_str)

    plaintext = str_to_bits(plaintext_str)

    # Step 1: Initial Permutation (IP)
    after_ip = permute(plaintext, IP)
    if verbose: print(f'  After IP         : {bits_to_str(after_ip)}')

    # Step 2: fk with K1
    after_fk1 = fk(after_ip, K1)
    if verbose: print(f'  After fk(K1)     : {bits_to_str(after_fk1)}')

    # Step 3: Switch (SW) - swap left and right halves
    after_sw = after_fk1[4:] + after_fk1[:4]
    if verbose: print(f'  After SW         : {bits_to_str(after_sw)}')

    # Step 4: fk with K2
    after_fk2 = fk(after_sw, K2)
    if verbose: print(f'  After fk(K2)     : {bits_to_str(after_fk2)}')

    # Step 5: Inverse Initial Permutation (IP-1)
    ciphertext = permute(after_fk2, IP_INV)
    if verbose: print(f'  Ciphertext       : {bits_to_str(ciphertext)}')

    return bits_to_str(ciphertext)


# -----------------------------------------------------------------------
# DECRYPTION
# -----------------------------------------------------------------------

def decrypt(ciphertext_str, key_str):
    """
    Decrypt 8-bit ciphertext using 10-bit key.
    Same as encryption but K1 and K2 are swapped:
    Steps: IP -> fk(K2) -> SW -> fk(K1) -> IP_INV
    """
    print('\n' + '='*55)
    print('DECRYPTION')
    print('='*55)
    print(f'  Ciphertext       : {ciphertext_str}')

    K1, K2 = generate_keys(key_str)

    ciphertext = str_to_bits(ciphertext_str)

    # Step 1: IP
    after_ip = permute(ciphertext, IP)
    print(f'  After IP         : {bits_to_str(after_ip)}')

    # Step 2: fk with K2 (NOTE: K2 first, opposite of encryption)
    after_fk2 = fk(after_ip, K2)
    print(f'  After fk(K2)     : {bits_to_str(after_fk2)}')

    # Step 3: SW
    after_sw = after_fk2[4:] + after_fk2[:4]
    print(f'  After SW         : {bits_to_str(after_sw)}')

    # Step 4: fk with K1 (NOTE: K1 second, opposite of encryption)
    after_fk1 = fk(after_sw, K1)
    print(f'  After fk(K1)     : {bits_to_str(after_fk1)}')

    # Step 5: IP-1
    plaintext = permute(after_fk1, IP_INV)
    print(f'  Recovered Plain  : {bits_to_str(plaintext)}')

    return bits_to_str(plaintext)


# -----------------------------------------------------------------------
# AVALANCHE EFFECT DEMONSTRATION
# -----------------------------------------------------------------------

def avalanche_effect(plaintext_str, key_str):
    """
    Demonstrate avalanche effect:
    Encrypt original plaintext, then change 1 bit and encrypt again.
    Compare the two ciphertexts.
    """
    print('\n' + '='*55)
    print('AVALANCHE EFFECT DEMONSTRATION')
    print('='*55)

    # Encrypt original
    ct1 = encrypt(plaintext_str, key_str, verbose=False)

    # Change the first bit (bit 0) of the plaintext
    bits = str_to_bits(plaintext_str)
    bits[0] ^= 1   # flip bit 0
    modified_pt = bits_to_str(bits)

    # Encrypt modified plaintext
    ct2 = encrypt(modified_pt, key_str, verbose=False)

    # Count differing bits
    diff = sum(b1 != b2 for b1, b2 in zip(ct1, ct2))
    percent = (diff / 8) * 100

    print(f'  Original Plaintext  : {plaintext_str}')
    print(f'  Modified Plaintext  : {modified_pt} (bit 0 flipped)')
    print(f'  Ciphertext 1        : {ct1}')
    print(f'  Ciphertext 2        : {ct2}')
    print(f'  Bits different      : {diff} out of 8')
    print(f'  Change percentage   : {percent:.1f}%')
    print()
    if diff >= 3:
        print('  [PASS] Avalanche Effect IS demonstrated!')
    else:
        print('  [WEAK] Avalanche Effect is weak for this input.')


def get_user_inputs():
    """Collect key and plaintext from command-line args or interactive input."""
    parser = argparse.ArgumentParser(description='Run the S-DES simulation with your own key and plaintext.')
    parser.add_argument('--key', help='10-bit binary key, for example 1010000010')
    parser.add_argument('--plaintext', help='8-bit binary plaintext, for example 11010110')
    parser.add_argument('--no-avalanche', action='store_true', help='Skip the avalanche effect demo')
    args = parser.parse_args()

    key = args.key or input('Enter a 10-bit binary key: ').strip()
    plaintext = args.plaintext or input('Enter an 8-bit binary plaintext: ').strip()

    key = validate_binary_input(key, 10, 'Key')
    plaintext = validate_binary_input(plaintext, 8, 'Plaintext')

    return key, plaintext, args.no_avalanche


# -----------------------------------------------------------------------
# MAIN PROGRAM
# -----------------------------------------------------------------------

if __name__ == '__main__':
    KEY, PLAINTEXT, SKIP_AVALANCHE = get_user_inputs()

    print('S-DES SIMULATION')
    print('Key       :', KEY)
    print('Plaintext :', PLAINTEXT)

    # Encrypt
    ciphertext = encrypt(PLAINTEXT, KEY)

    # Decrypt
    recovered  = decrypt(ciphertext, KEY)

    # Verify
    print('\nVERIFICATION:')
    print(f'  Original  Plaintext : {PLAINTEXT}')
    print(f'  Recovered Plaintext : {recovered}')
    if PLAINTEXT == recovered:
        print('  [PASS] Decryption is CORRECT!')
    else:
        print('  [FAIL] Decryption FAILED!')

    # Avalanche Effect
    if not SKIP_AVALANCHE:
        avalanche_effect(PLAINTEXT, KEY)