"""
============================================================
  Diffie-Hellman Key Exchange within IKE Simulation
  College Project — Network Security / Cryptography
  Test Data: p=23, g=5, a=6, b=15
============================================================
"""

import random
import sys

# Ensure console output uses UTF-8 so Unicode symbols print on Windows.
# Use getattr to avoid static-analysis errors about unknown `reconfigure` attribute.
import io
reconf = getattr(sys.stdout, "reconfigure", None)
if callable(reconf):
    try:
        reconf(encoding="utf-8")
        stderr_reconf = getattr(sys.stderr, "reconfigure", None)
        if callable(stderr_reconf):
            stderr_reconf(encoding="utf-8")
    except Exception:
        pass
else:
    # Fallback: wrap underlying buffer with a UTF-8 TextIOWrapper when possible.
    try:
        sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding="utf-8", errors="replace")
        sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding="utf-8", errors="replace")
    except Exception:
        pass

# ─────────────────────────────────────────
#  HELPER: CHECK IF NUMBER IS PRIME
# ─────────────────────────────────────────

def is_prime(n):
    """Return True if n is a prime number."""
    if n < 2:
        return False
    for i in range(2, int(n**0.5) + 1):
        if n % i == 0:
            return False
    return True


# ─────────────────────────────────────────
#  CORE DIFFIE-HELLMAN FUNCTIONS
# ─────────────────────────────────────────

def generate_public_key(g, private_key, p):
    """
    Compute public key using formula:
        public_key = g ^ private_key  mod  p
    Uses Python's built-in pow() for fast modular exponentiation.
    """
    return pow(g, private_key, p)


def compute_shared_key(other_public_key, my_private_key, p):
    """
    Compute shared secret using formula:
        shared_key = other_public_key ^ my_private_key  mod  p
    Both parties get the same result = g^(ab) mod p
    """
    return pow(other_public_key, my_private_key, p)


# ─────────────────────────────────────────
#  IKE PHASE 1 — DIFFIE-HELLMAN EXCHANGE
# ─────────────────────────────────────────

def ike_phase1(p, g, a, b, verbose=True):
    """
    IKE Phase 1: Secure channel creation via Diffie-Hellman.

    Steps:
      1. Both agree on public parameters p and g
      2. Each computes their public key
      3. Exchange public keys
      4. Each independently computes the shared secret
    """
    if verbose:
        print("=" * 52)
        print("  IKE Phase 1: Diffie-Hellman Key Exchange")
        print("=" * 52)

        print(f"\n  [PUBLIC PARAMETERS]")
        print(f"    Prime (p)     = {p}")
        print(f"    Generator (g) = {g}")

    # ── Alice's side ────────────────────────────
    A = generate_public_key(g, a, p)

    if verbose:
        print(f"\n  [ALICE]")
        print(f"    Private key (a)  = {a}  ← kept secret")
        print(f"    Public  key  A   = {g}^{a} mod {p}  =  {A}")

    # ── Bob's side ──────────────────────────────
    B = generate_public_key(g, b, p)

    if verbose:
        print(f"\n  [BOB]")
        print(f"    Private key (b)  = {b}  ← kept secret")
        print(f"    Public  key  B   = {g}^{b} mod {p}  =  {B}")

    # ── Key Exchange (over public network) ──────
    if verbose:
        print(f"\n  [KEY EXCHANGE OVER NETWORK]")
        print(f"    Alice  ──  sends A = {A}  ──→  Bob")
        print(f"    Bob    ──  sends B = {B}  ──→  Alice")

    # ── Compute Shared Secrets ──────────────────
    alice_shared = compute_shared_key(B, a, p)
    bob_shared   = compute_shared_key(A, b, p)

    if verbose:
        print(f"\n  [SHARED SECRET COMPUTATION]")
        print(f"    Alice: Shared = B^a mod p = {B}^{a} mod {p} = {alice_shared}")
        print(f"    Bob  : Shared = A^b mod p = {A}^{b} mod {p} = {bob_shared}")

    # ── Verification ────────────────────────────
    if verbose:
        print()
        if alice_shared == bob_shared:
            print(f"  ✔  [SUCCESS] Shared Secret Key = {alice_shared}")
            print(f"  ✔  Both parties hold the SAME key!")
        else:
            print(f"  ✘  [ERROR] Keys do not match! Check parameters.")
        print()

    return alice_shared, bob_shared, A, B


# ─────────────────────────────────────────
#  IKE PHASE 2 — DATA ENCRYPTION SETUP
# ─────────────────────────────────────────

def ike_phase2(shared_key, verbose=True):
    """
    IKE Phase 2: Use the shared key to establish IPsec SA.
    In real IKE this negotiates AES/3DES encryption for the data tunnel.
    """
    if verbose:
        print("=" * 52)
        print("  IKE Phase 2: IPsec SA — Encryption Tunnel")
        print("=" * 52)
        print(f"\n  [IPsec SA] Session key established : {shared_key}")
        print(f"  [IPsec SA] Encryption algorithm    : AES (simulated)")
        print(f"  [IPsec SA] Integrity algorithm     : HMAC-SHA256 (simulated)")
        print(f"  [IPsec SA] Secure tunnel           : ACTIVE")
        print(f"  [IPsec SA] All further data is now encrypted.")
        print()


# ─────────────────────────────────────────
#  STEP-BY-STEP DRY RUN DISPLAY
# ─────────────────────────────────────────

def dry_run(p, g, a, b):
    """
    Print a detailed step-by-step calculation for the viva/report.
    """
    print("=" * 52)
    print("  COMPLETE DRY RUN  (Step-by-Step)")
    print("=" * 52)
    print(f"\n  Given: p={p}, g={g}, a={a}, b={b}")

    print(f"\n  STEP 1 — Alice computes Public Key A")
    print(f"    A = g^a mod p")
    print(f"    A = {g}^{a} mod {p}")
    A = pow(g, a, p)
    print(f"    A = {g**a} mod {p}")
    print(f"    A = {A}")

    print(f"\n  STEP 2 — Bob computes Public Key B")
    print(f"    B = g^b mod p")
    print(f"    B = {g}^{b} mod {p}")
    B = pow(g, b, p)
    print(f"    B = {g**b} mod {p}")
    print(f"    B = {B}")

    print(f"\n  STEP 3 — Public Key Exchange")
    print(f"    Alice sends A = {A}  →  Bob")
    print(f"    Bob   sends B = {B}  →  Alice")

    print(f"\n  STEP 4 — Alice computes Shared Secret")
    alice_s = pow(B, a, p)
    print(f"    Shared = B^a mod p = {B}^{a} mod {p} = {alice_s}")

    print(f"\n  STEP 5 — Bob computes Shared Secret")
    bob_s = pow(A, b, p)
    print(f"    Shared = A^b mod p = {A}^{b} mod {p} = {bob_s}")

    print(f"\n  STEP 6 — Verification")
    if alice_s == bob_s:
        print(f"    Alice's key = {alice_s}")
        print(f"    Bob's   key = {bob_s}")
        print(f"    ✔  MATCH — Shared secret = {alice_s}")
    else:
        print(f"    ✘  MISMATCH — something went wrong")
    print()


# ─────────────────────────────────────────
#  RANDOM KEY DEMO
# ─────────────────────────────────────────

def random_key_demo(p, g):
    """Demonstrate DH with random private keys."""
    print("=" * 52)
    print("  RANDOM KEY DEMO")
    print("=" * 52)
    a_rand = random.randint(2, p - 2)
    b_rand = random.randint(2, p - 2)
    print(f"\n  Random private keys: a = {a_rand},  b = {b_rand}")
    ike_phase1(p, g, a_rand, b_rand, verbose=True)


# ─────────────────────────────────────────
#  SECURITY EXPLANATION
# ─────────────────────────────────────────

def security_info(p, g, A, B):
    """Explain why an attacker cannot break DH."""
    print("=" * 52)
    print("  SECURITY ANALYSIS")
    print("=" * 52)
    print(f"\n  What attacker can SEE:")
    print(f"    p = {p},  g = {g},  A = {A},  B = {B}")
    print(f"\n  What attacker CANNOT find:")
    print(f"    Private key 'a' from A = g^a mod p")
    print(f"    Private key 'b' from B = g^b mod p")
    print(f"\n  WHY? — Discrete Logarithm Problem:")
    print(f"    Reversing modular exponentiation is")
    print(f"    computationally infeasible for large primes.")
    print(f"    Real DH uses 2048-bit or 4096-bit primes.")
    print(f"    Even supercomputers cannot crack it.")
    print()


# ─────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────

if __name__ == "__main__":

    # ── Test data from assignment ──────────
    p = 23    # prime number  (public)
    g = 5     # generator     (public)
    a = 6     # Alice's private key (secret)
    b = 15    # Bob's private key   (secret)

    print("\n" + "=" * 52)
    print("  Diffie-Hellman Key Exchange within IKE")
    print("  College Project — Network Security")
    print("=" * 52 + "\n")

    # ── Full dry run ───────────────────────
    dry_run(p, g, a, b)

    # ── IKE Phase 1 ────────────────────────
    alice_key, bob_key, A, B = ike_phase1(p, g, a, b, verbose=True)

    # ── IKE Phase 2 ────────────────────────
    ike_phase2(alice_key, verbose=True)

    # ── Security info ──────────────────────
    security_info(p, g, A, B)

    # ── Random key demo ────────────────────
    random_key_demo(p, g)

    print("=" * 52)
    print("  Program Complete")
    print("=" * 52 + "\n")
