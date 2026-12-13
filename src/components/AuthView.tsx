import { useEffect, useState, type FormEvent } from 'react';
import { signOut } from 'firebase/auth';
import {
  AlertCircle,
  CheckCircle2,
  LogIn,
  UserPlus,
} from 'lucide-react';
import { auth, BOOTSTRAP_ADMIN_EMAIL } from '../firebase';
import {
  bindVerifiedManagerSessionInCloud,
  checkGoogleEmailIndexInCloud,
  fetchDynamicManagerAuthFromCloud,
  fetchStaffDirectoryByNikInCloud,
  findStaffDirectoryByEmailInCloud,
  getOwnerEmailHash,
  reclaimBootstrapOwnerEmailInCloud,
  registerNewBranchOwnerInCloud,
  submitStaffEmailClaimInCloud,
  updateStaffDirectoryEmailByAdmin,
  verifyAccessCodeInCloud,
  verifyAndBindGoogleEmailInCloud,
  verifyStaffLoginInCloud,
  type CloudApprovedMemberDoc,
} from '../services/branchSync';
import type {
  OwnerConfig,
  RegisteredAccount,
  StaffMember,
} from '../types/branch';
import {
  normalizeAccessCode,
  normalizeIdentityText,
  normalizeNikText,
} from '../utils/authCrypto';
import {
  isAsmenPosition,
  isMsaOrFsaPosition,
  isTamuPosition,
} from '../utils/excelParser';
import { formatNowShort } from '../utils/formatters';

export interface AccessLoginPayload {
  nik: string;
  name: string;
  email: string;
  position: string;
  accessMode: 'FULL' | 'SELECTED';
  assignedStaff: string;
  isOwner: boolean;
  savedSession: boolean;
  accessCode?: string;
}

export interface BranchRegisterPayload {
  nik: string;
  name: string;
  email: string;
  branchName?: string;
  accessCode: string;
}

export interface ConnectGoogleResult {
  ok: boolean;
  email?: string;
  errorTitle?: string;
  errorMessage?: string;
  isConfigOrDomainIssue?: boolean;
  isCancelled?: boolean;
}

interface AuthViewProps {
  ownerConfig: OwnerConfig;
  staffList: StaffMember[];
  cloudMembers: CloudApprovedMemberDoc[];
  registeredAccounts: RegisteredAccount[];
  branchAccessCode: string;
  isBranchRegistered: boolean;
  firebaseConfigured: boolean;
  firebaseConfigIssue?: string | null;
  cloudUserEmail: string | null;
  onConnectGoogle: () => Promise<ConnectGoogleResult>;
  externalNotice?: {
    nonce: number;
    error?: string;
    info?: string;
  } | null;
  onBranchRegisterSuccess: (payload: BranchRegisterPayload) => void;
  onAccessLoginSuccess: (payload: AccessLoginPayload) => void;
}

const STAFF_LOGIN_FAILED_MSG =
  'Login gagal. Periksa kembali NIK, Nama Staf, Email (Akun Google), atau Kode Akses dari Manajer Anda.';

const MANAGER_LOGIN_FAILED_MSG =
  'Login gagal. Periksa kembali NIK, Nama Staf, Email Pemilik, atau Kode Akses Manajer Cabang.';

const EMAIL_PATTERN = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

export function AuthView({
  ownerConfig,
  staffList,
  cloudMembers,
  registeredAccounts,
  branchAccessCode,
  isBranchRegistered,
  firebaseConfigured,
  firebaseConfigIssue,
  cloudUserEmail,
  onConnectGoogle,
  externalNotice,
  onBranchRegisterSuccess,
  onAccessLoginSuccess,
}: AuthViewProps) {
  const shouldStartRegister =
    !isBranchRegistered || !ownerConfig.nik.trim() || !ownerConfig.name.trim();
  const [authMode, setAuthMode] = useState<'REGISTER' | 'LOGIN'>(
    shouldStartRegister ? 'REGISTER' : 'LOGIN'
  );

  // Registration form fields
  const [regName, setRegName] = useState('');
  const [regNik, setRegNik] = useState('');
  const [regBranchName, setRegBranchName] = useState('');
  const [regEmail, setRegEmail] = useState(cloudUserEmail || '');
  const [regAccessCode, setRegAccessCode] = useState('');
  const [registering, setRegistering] = useState(false);

  // Login form fields
  const [nik, setNik] = useState('');
  const [name, setName] = useState('');
  const [jabatan, setJabatan] = useState<
    'MANAJER' | 'ASMEN' | 'MSA/FSA' | 'STAF LAPANG' | 'TAMU'
  >('STAF LAPANG');
  const [connectingGoogle, setConnectingGoogle] = useState(false);
  const [accessCode, setAccessCode] = useState('');
  const [fallbackEmail, setFallbackEmail] = useState(ownerConfig.email || '');
  const [allowLocalEmailFallback, setAllowLocalEmailFallback] = useState(
    !firebaseConfigured
  );
  const [firebaseAuthNotice, setFirebaseAuthNotice] = useState<{
    title: string;
    message: string;
  } | null>(
    !firebaseConfigured
      ? {
          title: 'Firebase Belum Terhubung (Mode Lokal Aktif)',
          message:
            firebaseConfigIssue ||
            'Konfigurasi Firebase belum aktif. Anda tetap bisa mendaftarkan cabang dan masuk menggunakan Email Pemilik tanpa terhambat.',
        }
      : null
  );

  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [infoMsg, setInfoMsg] = useState<string | null>(null);
  const [submitting, setSubmitting] = useState(false);
  const [resettingManagerEmail, setResettingManagerEmail] = useState(false);

  const isBootstrapAdminConnected =
    Boolean(cloudUserEmail) &&
    cloudUserEmail!.trim().toLowerCase() === BOOTSTRAP_ADMIN_EMAIL.toLowerCase();

  useEffect(() => {
    if (cloudUserEmail && !regEmail.trim()) {
      setRegEmail(cloudUserEmail.trim().toLowerCase());
    }
    if (cloudUserEmail) {
      setFallbackEmail(cloudUserEmail.trim().toLowerCase());
      setFirebaseAuthNotice(null);
    }
  }, [cloudUserEmail, regEmail]);

  useEffect(() => {
    if (!externalNotice) return;
    setErrorMsg(externalNotice.error || null);
    setInfoMsg(externalNotice.info || null);
  }, [externalNotice]);

  const handleConnectGoogleClick = async (syncToRegEmail = false) => {
    setErrorMsg(null);
    setConnectingGoogle(true);
    try {
      const res = await onConnectGoogle();
      if (res.ok) {
        setFirebaseAuthNotice(null);
        const connectedEmail = (
          res.email ||
          auth.currentUser?.email ||
          ''
        )
          .trim()
          .toLowerCase();
        if (connectedEmail) {
          if (syncToRegEmail) setRegEmail(connectedEmail);
          setFallbackEmail(connectedEmail);
        }
      } else if (res.isConfigOrDomainIssue) {
        setAllowLocalEmailFallback(true);
        setFirebaseAuthNotice({
          title: res.errorTitle || 'Layanan Login Google Belum Aktif',
          message:
            res.errorMessage ||
            'Anda tetap dapat melanjutkan pendaftaran atau login dengan Email terdaftar (Mode Lokal).',
        });
      } else if (!res.isCancelled && res.errorMessage) {
        setErrorMsg(res.errorMessage);
      }
    } finally {
      setConnectingGoogle(false);
    }
  };

  const getKnownOwnerEmails = (): Set<string> => {
    const ownerNorm = normalizeNikText(ownerConfig.nik);
    const set = new Set<string>();
    if (ownerConfig.email?.trim()) {
      set.add(ownerConfig.email.trim().toLowerCase());
    } else if (ownerNorm) {
      set.add(BOOTSTRAP_ADMIN_EMAIL.toLowerCase());
    }
    staffList.forEach((st) => {
      if (
        st.email?.trim() &&
        (st.isOwner || (ownerNorm && normalizeNikText(st.nik) === ownerNorm))
      ) {
        set.add(st.email.trim().toLowerCase());
      }
    });
    cloudMembers.forEach((m) => {
      if (
        m.email?.trim() &&
        ownerNorm &&
        normalizeNikText(m.nik) === ownerNorm
      ) {
        set.add(m.email.trim().toLowerCase());
      }
    });
    registeredAccounts.forEach((acc) => {
      if (
        acc.email?.trim() &&
        ownerNorm &&
        normalizeNikText(acc.nik) === ownerNorm
      ) {
        set.add(acc.email.trim().toLowerCase());
      }
    });
    return set;
  };

  const getDeviceLabel = () => {
    if (navigator.userAgent.includes('Android')) {
      return 'Android App / Browser';
    }
    if (/iPhone|iPad/i.test(navigator.userAgent)) {
      return 'iPhone / iPad PWA';
    }
    return 'Browser Desktop';
  };

  const hasLocalEmailConflict = (
    emailToCheck: string,
    targetNik: string
  ): boolean => {
    const emailNorm = emailToCheck.trim().toLowerCase();
    const targetNorm = normalizeNikText(targetNik);
    if (!emailNorm || !targetNorm) return false;

    return (
      staffList.some(
        (st) =>
          st.email?.trim().toLowerCase() === emailNorm &&
          normalizeNikText(st.nik) !== targetNorm
      ) ||
      cloudMembers.some(
        (m) =>
          m.email?.trim().toLowerCase() === emailNorm &&
          normalizeNikText(m.nik) !== targetNorm
      ) ||
      registeredAccounts.some(
        (acc) =>
          acc.email?.trim().toLowerCase() === emailNorm &&
          normalizeNikText(acc.nik) !== targetNorm
      )
    );
  };

  const hasLocalNikBoundToOtherEmail = (
    emailToCheck: string,
    targetNik: string
  ): boolean => {
    const emailNorm = emailToCheck.trim().toLowerCase();
    const targetNorm = normalizeNikText(targetNik);
    if (!emailNorm || !targetNorm) return false;

    return (
      staffList.some(
        (st) =>
          normalizeNikText(st.nik) === targetNorm &&
          Boolean(st.email?.trim()) &&
          st.email!.trim().toLowerCase() !== emailNorm
      ) ||
      cloudMembers.some(
        (m) =>
          normalizeNikText(m.nik) === targetNorm &&
          Boolean(m.email?.trim()) &&
          m.email!.trim().toLowerCase() !== emailNorm
      ) ||
      registeredAccounts.some(
        (acc) =>
          normalizeNikText(acc.nik) === targetNorm &&
          Boolean(acc.email?.trim()) &&
          acc.email!.trim().toLowerCase() !== emailNorm
      )
    );
  };

  const rejectConflictingGoogleSession = async (message: string) => {
    try {
      if (auth.currentUser) {
        await signOut(auth);
      }
    } catch {
      // ignore signOut errors
    }
    setErrorMsg(message);
  };

  const handleBootstrapManagerReset = async () => {
    const cleanEmail = (cloudUserEmail || '').trim().toLowerCase();
    if (
      cleanEmail !== BOOTSTRAP_ADMIN_EMAIL.toLowerCase() ||
      !auth.currentUser?.uid
    ) {
      setErrorMsg(
        'Hubungkan akun Google Admin Utama terlebih dahulu untuk mereset email Manajer.'
      );
      return;
    }
    setErrorMsg(null);
    setInfoMsg(null);
    setResettingManagerEmail(true);
    try {
      const targetNik = (nik.trim() || ownerConfig.nik).trim();
      const targetName = (name.trim() || ownerConfig.name)
        .trim()
        .toUpperCase();
      if (typeof navigator === 'undefined' || navigator.onLine) {
        await reclaimBootstrapOwnerEmailInCloud({
          uid: auth.currentUser.uid,
          email: cleanEmail,
          nik: targetNik,
          name: targetName,
          accessCode: normalizeAccessCode(accessCode) || branchAccessCode,
        });
      }
      onAccessLoginSuccess({
        nik: targetNik,
        name: targetName,
        email: cleanEmail,
        position: 'MANAGER CABANG',
        accessMode: 'FULL',
        assignedStaff: 'ALL',
        isOwner: true,
        savedSession: true,
      });
    } catch (err) {
      console.error('Reset email Manajer gagal:', err);
      setErrorMsg(
        'Gagal mereset ikatan email Manajer di server. Periksa koneksi internet lalu coba lagi.'
      );
    } finally {
      setResettingManagerEmail(false);
    }
  };

  const handleRegisterSubmit = async (e: FormEvent) => {
    e.preventDefault();
    setErrorMsg(null);
    setInfoMsg(null);

    const cleanName = regName.trim().toUpperCase();
    const cleanNik = regNik.trim();
    const cleanBranchName = regBranchName.trim().slice(0, 120);
    const cleanEmail = (regEmail || cloudUserEmail || '').trim().toLowerCase();
    const cleanCode = normalizeAccessCode(regAccessCode);

    const missing: string[] = [];
    if (!cleanName) missing.push('Nama Pemilik');
    if (!cleanNik) missing.push('NIK');
    if (!cleanEmail) missing.push('Email');
    if (!cleanCode) missing.push('Kode Akses Cabang');
    if (missing.length > 0) {
      setErrorMsg(
        `Lengkapi data pendaftaran berikut terlebih dahulu: ${missing.join(', ')}.`
      );
      return;
    }
    if (!EMAIL_PATTERN.test(cleanEmail)) {
      setErrorMsg('Format Email tidak valid. Masukkan alamat email yang benar.');
      return;
    }
    if (cleanCode.length < 3) {
      setErrorMsg('Kode Akses Cabang minimal 3 karakter.');
      return;
    }

    const connectedGoogleEmail = (cloudUserEmail || '').trim().toLowerCase();
    if (connectedGoogleEmail && connectedGoogleEmail !== cleanEmail) {
      setErrorMsg(
        `Akun Google yang terhubung (${connectedGoogleEmail}) berbeda dengan Email Pemilik yang diisi (${cleanEmail}). Samakan email atau klik Ganti Akun Google.`
      );
      return;
    }

    setRegistering(true);
    try {
      let cloudRegStatus:
        | 'CLOUD_INITIALIZED'
        | 'ALREADY_INITIALIZED_LOCAL_SAVED'
        | 'OFFLINE_LOCAL_SAVED'
        | 'LOCAL_ONLY_NO_GOOGLE' = firebaseConfigured
        ? 'LOCAL_ONLY_NO_GOOGLE'
        : 'OFFLINE_LOCAL_SAVED';

      const uid =
        firebaseConfigured &&
        auth.currentUser?.uid &&
        connectedGoogleEmail === cleanEmail
          ? auth.currentUser.uid
          : undefined;
      if (uid && (typeof navigator === 'undefined' || navigator.onLine)) {
        try {
          const regRes = await registerNewBranchOwnerInCloud({
            uid,
            email: cleanEmail,
            nik: cleanNik,
            name: cleanName,
            branchName: cleanBranchName || undefined,
            accessCode: cleanCode,
            deviceLabel: getDeviceLabel(),
            lastLoginLabel: formatNowShort(),
          });
          cloudRegStatus = regRes.status;
        } catch (cloudErr) {
          console.warn(
            'Pendaftaran cloud dilewati, lanjut simpan cabang lokal:',
            cloudErr
          );
          cloudRegStatus = 'OFFLINE_LOCAL_SAVED';
        }
      }

      onBranchRegisterSuccess({
        nik: cleanNik,
        name: cleanName,
        email: cleanEmail,
        ...(cleanBranchName ? { branchName: cleanBranchName } : {}),
        accessCode: cleanCode,
      });

      // Redirect directly to Login pre-filled with the newly registered owner account
      setNik(cleanNik);
      setName(cleanName);
      setJabatan('MANAJER');
      setAccessCode(cleanCode);
      setFallbackEmail(cleanEmail);
      setAuthMode('LOGIN');
      if (!firebaseConfigured || allowLocalEmailFallback) {
        setInfoMsg(
          `Pendaftaran cabang berhasil untuk ${cleanName} (Mode Lokal). Data & Email ${cleanEmail} sudah terisi—tekan Masuk untuk membuka seluruh menu aplikasi.`
        );
      } else if (cloudRegStatus === 'CLOUD_INITIALIZED') {
        setInfoMsg(
          `Pendaftaran cabang & akun pemilik Firebase (${cleanEmail}) berhasil untuk ${cleanName}. Silakan tekan Masuk untuk membuka seluruh menu aplikasi.`
        );
      } else if (connectedGoogleEmail === cleanEmail) {
        setInfoMsg(
          `Pendaftaran cabang berhasil untuk ${cleanName}. Silakan tekan Masuk untuk membuka seluruh menu aplikasi.`
        );
      } else {
        setInfoMsg(
          `Pendaftaran cabang berhasil untuk ${cleanName}. Hubungkan Akun Google (${cleanEmail}) agar terhubung ke penyimpanan Firebase, lalu tekan Masuk.`
        );
      }
    } catch (err) {
      console.error('Register branch error:', err);
      setErrorMsg('Pendaftaran cabang gagal diproses. Silakan coba lagi.');
    } finally {
      setRegistering(false);
    }
  };

  const handleSubmit = async (e: FormEvent) => {
    e.preventDefault();
    setErrorMsg(null);
    setInfoMsg(null);

    const isOfflineOrFallbackMode =
      !firebaseConfigured ||
      allowLocalEmailFallback ||
      (typeof navigator !== 'undefined' && !navigator.onLine);

    const cleanNik = nik.trim();
    const cleanName = name.trim();
    const cleanEmail = (
      cloudUserEmail ||
      (isOfflineOrFallbackMode ? fallbackEmail : '')
    )
      .trim()
      .toLowerCase();
    const cleanCode = normalizeAccessCode(accessCode);

    if (!cleanEmail) {
      setErrorMsg(
        isOfflineOrFallbackMode
          ? 'Login gagal. Masukkan Email Pemilik / Staf yang terdaftar atau hubungkan Akun Google terlebih dahulu.'
          : 'Login gagal. Bagian yang tidak sesuai: Email (Akun Google) belum terhubung. Hubungkan akun Google Anda terlebih dahulu sebelum menekan Masuk.'
      );
      return;
    }

    if (!cloudUserEmail && !EMAIL_PATTERN.test(cleanEmail)) {
      setErrorMsg(
        'Format Email tidak valid. Masukkan alamat email yang benar untuk login.'
      );
      return;
    }

    const missingFields: string[] = [];
    if (!cleanNik) missingFields.push('NIK');
    if (!cleanName) missingFields.push('Nama Staf');
    if (!cleanCode) missingFields.push('Kode Akses');
    if (missingFields.length > 0) {
      setErrorMsg(
        `Lengkapi bagian berikut sebelum Masuk: ${missingFields.join(', ')}.`
      );
      return;
    }

    setSubmitting(true);
    try {
      const codeVerification = await verifyAccessCodeInCloud(cleanCode);
      const localCodeMatches =
        normalizeAccessCode(branchAccessCode) !== '' &&
        cleanCode === normalizeAccessCode(branchAccessCode);

      const codeValid =
        codeVerification.cloudInitialized && !codeVerification.offlineFallback
          ? codeVerification.valid
          : codeVerification.valid || localCodeMatches;

      const staffLookup = await verifyStaffLoginInCloud(cleanNik, cleanName);

      if (jabatan === 'MANAJER') {
        const hasVerifiedGoogleUid = Boolean(
          firebaseConfigured && auth.currentUser?.uid && cloudUserEmail
        );
        const [dynAuth, enteredEmailHash] = await Promise.all([
          fetchDynamicManagerAuthFromCloud({
            nik: cleanNik,
            email: cleanEmail,
          }),
          getOwnerEmailHash(cleanEmail),
        ]);

        const localOwnerEmail = (ownerConfig.email || '').trim().toLowerCase();
        const localOwnerNikNorm = normalizeNikText(ownerConfig.nik);
        const localOwnerNameNorm = normalizeIdentityText(ownerConfig.name);
        const localNikMatches =
          Boolean(localOwnerNikNorm) &&
          normalizeNikText(cleanNik) === localOwnerNikNorm;
        const localNameMatches =
          Boolean(localOwnerNameNorm) &&
          normalizeIdentityText(cleanName) === localOwnerNameNorm;
        const localIdentityMatches = localNikMatches && localNameMatches;
        const localEmailMatches =
          Boolean(localOwnerEmail) && cleanEmail === localOwnerEmail;

        const isBootstrapEmail =
          cleanEmail === BOOTSTRAP_ADMIN_EMAIL.toLowerCase();

        // Check cloud ownership records dynamically (works for registered, transferred, or bootstrap owners)
        const cloudHasOwnerRecord = Boolean(
          dynAuth.effectiveOwnerEmailHash ||
            dynAuth.secretOwnerEmail ||
            dynAuth.configOwnerEmail ||
            dynAuth.staffDirOwnerEmail ||
            (staffLookup.found &&
              staffLookup.entry?.isOwner &&
              staffLookup.entry?.ownerEmailHash)
        );
        const cloudEmailMatches =
          (Boolean(dynAuth.secretOwnerEmail) &&
            dynAuth.secretOwnerEmail === cleanEmail) ||
          (Boolean(dynAuth.configOwnerEmail) &&
            dynAuth.configOwnerEmail === cleanEmail) ||
          (Boolean(dynAuth.secretOwnerEmailHash) &&
            dynAuth.secretOwnerEmailHash === enteredEmailHash) ||
          (Boolean(dynAuth.statusOwnerEmailHash) &&
            dynAuth.statusOwnerEmailHash === enteredEmailHash) ||
          (Boolean(dynAuth.staffDirOwnerEmail) &&
            dynAuth.staffDirOwnerEmail === cleanEmail) ||
          (Boolean(
            staffLookup.found &&
              staffLookup.entry?.isOwner &&
              staffLookup.entry?.ownerEmailHash
          ) &&
            staffLookup.entry!.ownerEmailHash === enteredEmailHash);

        const hasDirOwnerEntry = Boolean(dynAuth.staffDirEntry?.isOwner);
        const dirNikMatches =
          hasDirOwnerEntry &&
          normalizeNikText(dynAuth.staffDirEntry!.nik) ===
            normalizeNikText(cleanNik);
        const dirNameMatches =
          hasDirOwnerEntry &&
          normalizeIdentityText(dynAuth.staffDirEntry!.name) ===
            normalizeIdentityText(cleanName);
        const dirIdentityMatches = dirNikMatches && dirNameMatches;

        const configIdentityMatches =
          Boolean(dynAuth.configOwnerNik && dynAuth.configOwnerName) &&
          normalizeNikText(dynAuth.configOwnerNik) ===
            normalizeNikText(cleanNik) &&
          normalizeIdentityText(dynAuth.configOwnerName) ===
            normalizeIdentityText(cleanName);

        const lookupOwnerMatches = Boolean(
          staffLookup.found &&
            staffLookup.entry?.isOwner &&
            staffLookup.entry?.active
        );

        // Standalone branch registered on this device (or local fallback when Firebase config/domain/network unavailable)
        const localRegisteredOwnerAuthorized =
          (hasVerifiedGoogleUid || isOfflineOrFallbackMode) &&
          localEmailMatches &&
          localIdentityMatches &&
          localCodeMatches;

        const cloudOwnerEmailAuthorized =
          hasVerifiedGoogleUid &&
          (cloudEmailMatches ||
            (!cloudHasOwnerRecord &&
              (localEmailMatches ||
                (!localOwnerEmail && isBootstrapEmail))));

        const cloudOwnerIdentityAuthorized = hasDirOwnerEntry
          ? dirIdentityMatches
          : configIdentityMatches ||
            lookupOwnerMatches ||
            localIdentityMatches ||
            (!cloudHasOwnerRecord && !localOwnerNikNorm && isBootstrapEmail);

        const cloudOwnerAuthorized =
          cloudOwnerEmailAuthorized &&
          codeValid &&
          cloudOwnerIdentityAuthorized;

        if (!cloudOwnerAuthorized && !localRegisteredOwnerAuthorized) {
          const mismatches: string[] = [];
          const identityOk =
            cloudOwnerIdentityAuthorized || localIdentityMatches;
          const emailOk =
            cloudOwnerEmailAuthorized ||
            ((hasVerifiedGoogleUid || isOfflineOrFallbackMode) &&
              localEmailMatches);
          const effectiveCodeOk = codeValid || localCodeMatches;

          if (!identityOk) {
            if (hasDirOwnerEntry) {
              if (!dirNikMatches) mismatches.push('NIK');
              if (!dirNameMatches) mismatches.push('Nama Staf');
            } else {
              if (!localNikMatches) mismatches.push('NIK');
              if (!localNameMatches) mismatches.push('Nama Staf');
            }
          }
          if (!emailOk) {
            mismatches.push(
              cloudUserEmail ? 'Email (Akun Google)' : 'Email Pemilik'
            );
          }
          if (!effectiveCodeOk) {
            mismatches.push('Kode Akses');
          }
          if (mismatches.length === 0) {
            mismatches.push(
              'NIK',
              'Nama Staf',
              'Email (Akun Google)',
              'Kode Akses'
            );
          }

          if (!emailOk && cloudUserEmail) {
            await rejectConflictingGoogleSession(
              `Login Manajer gagal. Bagian yang tidak cocok: ${mismatches.join(', ')}. Pastikan Anda menghubungkan Akun Google Pemilik Cabang yang terdaftar.`
            );
            return;
          }

          setErrorMsg(
            `Login Manajer gagal. Bagian yang tidak cocok: ${mismatches.join(', ')}. Periksa kembali data Manajer Anda.`
          );
          return;
        }

        const resolvedOwnerNik =
          (cloudOwnerAuthorized && hasDirOwnerEntry && dynAuth.staffDirEntry?.nik) ||
          (cloudOwnerAuthorized && dynAuth.configOwnerNik) ||
          cleanNik ||
          ownerConfig.nik;
        const resolvedOwnerName = (
          (cloudOwnerAuthorized &&
            hasDirOwnerEntry &&
            dynAuth.staffDirEntry?.name) ||
          (cloudOwnerAuthorized && dynAuth.configOwnerName) ||
          cleanName ||
          ownerConfig.name
        ).toUpperCase();
        const resolvedSavedSession =
          staffLookup.entry?.savedSession ??
          dynAuth.staffDirEntry?.savedSession ??
          true;

        if (
          firebaseConfigured &&
          auth.currentUser?.uid &&
          cloudUserEmail &&
          (typeof navigator === 'undefined' || navigator.onLine)
        ) {
          if (cloudOwnerAuthorized || !dynAuth.branchAccessInitialized) {
            await bindVerifiedManagerSessionInCloud({
              uid: auth.currentUser.uid,
              email: cleanEmail,
              nik: resolvedOwnerNik,
              name: resolvedOwnerName,
              accessCode: cleanCode,
              staffDirId:
                staffLookup.entry?.staffDirId || dynAuth.staffDirEntry?.id,
              deviceLabel: getDeviceLabel(),
              lastLoginLabel: formatNowShort(),
            });
          }
        }

        onAccessLoginSuccess({
          nik: resolvedOwnerNik,
          name: resolvedOwnerName,
          email: cleanEmail,
          position: 'MANAGER CABANG',
          accessMode: 'FULL',
          assignedStaff: 'ALL',
          isOwner: true,
          savedSession: resolvedSavedSession !== false,
          accessCode: cleanCode,
        });
        return;
      }

      // Jabatan === 'Staf' (ASMEN / MSA/FSA / STAF LAPANG)
      const [staffDynAuth, staffEnteredEmailHash] = await Promise.all([
        fetchDynamicManagerAuthFromCloud({ nik: cleanNik, email: cleanEmail }),
        getOwnerEmailHash(cleanEmail),
      ]);
      const cloudSaysEmailIsOwner =
        Boolean(
          staffDynAuth.staffDirEntry?.isOwner &&
            staffDynAuth.staffDirOwnerEmail === cleanEmail
        ) ||
        (Boolean(staffDynAuth.secretOwnerEmailHash) &&
          staffDynAuth.secretOwnerEmailHash === staffEnteredEmailHash) ||
        (Boolean(staffDynAuth.statusOwnerEmailHash) &&
          staffDynAuth.statusOwnerEmailHash === staffEnteredEmailHash);
      const isCloudOfflineForOwnerCheck =
        !codeVerification.cloudInitialized ||
        codeVerification.offlineFallback ||
        staffDynAuth.offlineFallback ||
        !staffDynAuth.effectiveOwnerEmailHash;

      if (
        cloudSaysEmailIsOwner ||
        (isCloudOfflineForOwnerCheck && getKnownOwnerEmails().has(cleanEmail))
      ) {
        const mismatches = ['Email (Akun Google)', 'Jabatan'];
        if (!codeValid) mismatches.push('Kode Akses');
        await rejectConflictingGoogleSession(
          `Login gagal. Bagian yang tidak cocok: ${mismatches.join(', ')}. Akun Google ${cleanEmail} terdaftar untuk Manajer Cabang, silakan gunakan akun Google pribadi staf atau pilih jabatan MANAJER.`
        );
        return;
      }

      const nowStr = formatNowShort();
      const deviceLabel = getDeviceLabel();

      const completeStaffLogin = async (opts: {
        resolvedNik: string;
        resolvedName: string;
        resolvedPosition: string;
        resolvedAccessMode: 'FULL' | 'SELECTED';
        resolvedAssignedStaff: string;
        savedSession: boolean;
        staffDirId?: string;
        loginHash?: string;
      }) => {
        const activeUid = auth.currentUser?.uid || '';
        if (!activeUid) {
          setErrorMsg(
            'Bagian yang tidak sesuai: Email (Akun Google) belum terhubung. Silakan klik Hubungkan / Login dengan Google terlebih dahulu.'
          );
          return false;
        }

        const bindRes = await verifyAndBindGoogleEmailInCloud({
          uid: activeUid,
          email: cleanEmail,
          nik: opts.resolvedNik,
          staffDirId: opts.staffDirId,
          isOwner: false,
        });
        if (!bindRes.ok) {
          await rejectConflictingGoogleSession(
            `Login gagal. Bagian yang tidak cocok: Email (Akun Google). ${bindRes.message}`
          );
          return false;
        }
        if (bindRes.offlineFallback) {
          if (hasLocalEmailConflict(cleanEmail, opts.resolvedNik)) {
            await rejectConflictingGoogleSession(
              'Login gagal. Bagian yang tidak cocok: Email (Akun Google). Akun Google ini sudah terdaftar untuk staf lain. Silakan gunakan akun Google pribadi Anda sendiri.'
            );
            return false;
          }
          if (hasLocalNikBoundToOtherEmail(cleanEmail, opts.resolvedNik)) {
            await rejectConflictingGoogleSession(
              'Login gagal. Bagian yang tidak cocok: Email (Akun Google). NIK ini sudah terikat dengan akun Google lain. Hubungi Manajer Cabang untuk Reset Email jika ingin mengganti akun.'
            );
            return false;
          }
        }

        if (opts.staffDirId && auth.currentUser?.emailVerified) {
          await updateStaffDirectoryEmailByAdmin({
            staffDirId: opts.staffDirId,
            email: cleanEmail,
          });
        }
        if (opts.staffDirId && opts.loginHash && codeVerification.codeHash) {
          await submitStaffEmailClaimInCloud({
            loginHash: opts.loginHash,
            codeHash: codeVerification.codeHash,
            staffDirId: opts.staffDirId,
            email: cleanEmail,
            device: deviceLabel,
            lastLogin: nowStr,
          });
        }

        onAccessLoginSuccess({
          nik: opts.resolvedNik,
          name: opts.resolvedName,
          email: cleanEmail,
          position: opts.resolvedPosition,
          accessMode: opts.resolvedAccessMode,
          assignedStaff: opts.resolvedAssignedStaff,
          isOwner: false,
          savedSession: opts.savedSession,
        });
        return true;
      };

      if (staffLookup.found && staffLookup.entry) {
        const entry = staffLookup.entry;
        if (entry.isOwner) {
          const mismatches = ['Jabatan'];
          if (!codeValid) mismatches.push('Kode Akses');
          setErrorMsg(
            `Login gagal. Bagian yang tidak cocok: ${mismatches.join(' dan ')}. NIK dan Nama ini terdaftar sebagai Manajer Cabang, silakan pilih jabatan MANAJER.`
          );
          return;
        }
        if (!entry.active) {
          setErrorMsg(
            'Login gagal. Akun staf dengan NIK dan Nama tersebut berstatus nonaktif. Hubungi Manajer Cabang.'
          );
          return;
        }
        if (!codeValid) {
          setErrorMsg(
            'Login gagal. Bagian yang tidak cocok: Kode Akses. NIK dan Nama Staf sudah sesuai, silakan periksa kembali Kode Akses dari Manajer Anda.'
          );
          return;
        }

        const localMatch = staffList.find(
          (st) => normalizeNikText(st.nik) === normalizeNikText(cleanNik)
        );
        const cloudMatch = cloudMembers.find(
          (m) => normalizeNikText(m.nik) === normalizeNikText(cleanNik)
        );

        const resolvedNik = localMatch?.nik || cleanNik;
        const resolvedName = (
          localMatch?.name ||
          cloudMatch?.name ||
          cleanName
        ).toUpperCase();
        const resolvedPosition =
          entry.position ||
          localMatch?.position ||
          cloudMatch?.position ||
          jabatan;

        const isRegisteredTamu = isTamuPosition(resolvedPosition);
        if (jabatan === 'TAMU' && !isRegisteredTamu) {
          setErrorMsg(
            `Login gagal. Bagian yang tidak cocok: Jabatan. NIK dan Nama ini terdaftar sebagai ${resolvedPosition}, bukan TAMU.`
          );
          return;
        }
        if (jabatan !== 'TAMU' && isRegisteredTamu) {
          setErrorMsg(
            'Login gagal. Bagian yang tidak cocok: Jabatan. NIK dan Nama ini terdaftar sebagai TAMU, silakan pilih jabatan TAMU.'
          );
          return;
        }

        const resolvedAccessMode: 'FULL' | 'SELECTED' =
          isMsaOrFsaPosition(resolvedPosition) ||
          isAsmenPosition(resolvedPosition) ||
          isRegisteredTamu ||
          entry.accessMode === 'FULL' ||
          localMatch?.accessMode === 'FULL' ||
          cloudMatch?.accessMode === 'FULL'
            ? 'FULL'
            : 'SELECTED';
        const candidateAssigned = String(
          localMatch?.assignedStaff || cloudMatch?.assignedStaff || ''
        ).trim();
        const resolvedAssignedStaff =
          resolvedAccessMode === 'FULL'
            ? 'ALL'
            : candidateAssigned && candidateAssigned.toUpperCase() !== 'ALL'
            ? candidateAssigned
            : resolvedName;

        await completeStaffLogin({
          resolvedNik,
          resolvedName,
          resolvedPosition: isRegisteredTamu ? 'TAMU' : resolvedPosition,
          resolvedAccessMode,
          resolvedAssignedStaff,
          savedSession: entry.savedSession !== false,
          staffDirId: entry.staffDirId,
          loginHash: staffLookup.loginHash,
        });
        return;
      }

      // Direct staffDirectory fallback + granular mismatch diagnosis
      if (!staffLookup.offlineFallback) {
        try {
          const nikLookup = await fetchStaffDirectoryByNikInCloud(cleanNik);
          if (nikLookup.status === 'FOUND') {
            const dirEntry = nikLookup.entry;
            const nameMatches =
              normalizeIdentityText(dirEntry.name) ===
              normalizeIdentityText(cleanName);
            const existingDirEmail = (dirEntry.email || '').trim().toLowerCase();
            const emailMismatch =
              Boolean(existingDirEmail) && existingDirEmail !== cleanEmail;

            if (dirEntry.isOwner) {
              const mismatches = ['Jabatan'];
              if (!nameMatches) mismatches.unshift('Nama Staf');
              if (emailMismatch) mismatches.push('Email (Akun Google)');
              if (!codeValid) mismatches.push('Kode Akses');
              setErrorMsg(
                `Login gagal. Bagian yang tidak cocok: ${mismatches.join(', ')}. NIK ${cleanNik} terdaftar sebagai Manajer Cabang, silakan pilih jabatan MANAJER.`
              );
              return;
            }

            const resolvedPos = dirEntry.position || jabatan;
            const isRegisteredTamu = isTamuPosition(resolvedPos);
            const positionMatchesTamu =
              (jabatan === 'TAMU') === isRegisteredTamu;

            if (!nameMatches || emailMismatch || !codeValid || !positionMatchesTamu) {
              const mismatches: string[] = [];
              if (!nameMatches) mismatches.push('Nama Staf');
              if (!positionMatchesTamu) mismatches.push('Jabatan');
              if (emailMismatch) mismatches.push('Email (Akun Google)');
              if (!codeValid) mismatches.push('Kode Akses');
              setErrorMsg(
                `Login gagal. Bagian yang tidak cocok: ${mismatches.join(', ')}. NIK sudah terdaftar, silakan periksa kembali ${mismatches.join(' dan ')} Anda.`
              );
              return;
            }

            // NIK, Nama Staf, Jabatan, Email, and Kode Akses all match staffDirectory!
            const resolvedAccess: 'FULL' | 'SELECTED' =
              isMsaOrFsaPosition(resolvedPos) ||
              isAsmenPosition(resolvedPos) ||
              isRegisteredTamu ||
              dirEntry.accessMode === 'FULL'
                ? 'FULL'
                : 'SELECTED';
            const dirAssigned = String(dirEntry.assignedStaff || '').trim();
            const resolvedAssigned =
              resolvedAccess === 'FULL'
                ? 'ALL'
                : dirAssigned && dirAssigned.toUpperCase() !== 'ALL'
                ? dirAssigned
                : dirEntry.name;
            await completeStaffLogin({
              resolvedNik: dirEntry.nik,
              resolvedName: dirEntry.name.toUpperCase(),
              resolvedPosition: isRegisteredTamu ? 'TAMU' : resolvedPos,
              resolvedAccessMode: resolvedAccess,
              resolvedAssignedStaff: resolvedAssigned,
              savedSession: dirEntry.savedSession !== false,
              staffDirId: dirEntry.id,
              loginHash: staffLookup.loginHash,
            });
            return;
          }

          if (nikLookup.status === 'ALREADY_BOUND') {
            const mismatches = ['Email (Akun Google)'];
            if (!codeValid) mismatches.push('Kode Akses');
            await rejectConflictingGoogleSession(
              `Login gagal. Bagian yang tidak cocok: ${mismatches.join(' dan ')}. NIK ${cleanNik} sudah terikat dengan akun Google lain (hubungi Manajer Cabang untuk Reset Email atau Perbaiki Indeks Login).`
            );
            return;
          }
        } catch {
          // continue to remaining diagnostics / offline fallback
        }
      }

      // Fallback only when cloud directory has not been initialized yet or offline
      const canUseLocalRegistry =
        !codeVerification.cloudInitialized ||
        codeVerification.offlineFallback ||
        staffLookup.offlineFallback;

      if (canUseLocalRegistry) {
        const normNik = normalizeNikText(cleanNik);
        const normName = normalizeIdentityText(cleanName);
        const ownerNorm = normalizeNikText(ownerConfig.nik);

        const matchedLocal = staffList.find(
          (st) =>
            !st.isOwner &&
            normalizeNikText(st.nik) !== ownerNorm &&
            normalizeNikText(st.nik) === normNik &&
            normalizeIdentityText(st.name) === normName
        );
        const matchedCloud = cloudMembers.find(
          (m) =>
            m.active !== false &&
            normalizeNikText(m.nik) !== ownerNorm &&
            normalizeNikText(m.nik) === normNik &&
            normalizeIdentityText(m.name) === normName
        );

        const found = matchedLocal || matchedCloud;
        if (found) {
          if (!codeValid) {
            setErrorMsg(
              'Login gagal. Bagian yang tidak cocok: Kode Akses. NIK dan Nama Staf sudah sesuai, silakan periksa kembali Kode Akses dari Manajer Anda.'
            );
            return;
          }
          const resolvedNik = found.nik;
          if (auth.currentUser?.uid) {
            const bindRes = await verifyAndBindGoogleEmailInCloud({
              uid: auth.currentUser.uid,
              email: cleanEmail,
              nik: resolvedNik,
              isOwner: false,
            });
            if (!bindRes.ok) {
              await rejectConflictingGoogleSession(
                `Login gagal. Bagian yang tidak cocok: Email (Akun Google). ${bindRes.message}`
              );
              return;
            }
          }
          if (hasLocalEmailConflict(cleanEmail, resolvedNik)) {
            await rejectConflictingGoogleSession(
              'Login gagal. Bagian yang tidak cocok: Email (Akun Google). Akun Google ini sudah terdaftar untuk staf lain. Silakan gunakan akun Google pribadi Anda sendiri.'
            );
            return;
          }
          if (hasLocalNikBoundToOtherEmail(cleanEmail, resolvedNik)) {
            await rejectConflictingGoogleSession(
              'Login gagal. Bagian yang tidak cocok: Email (Akun Google). NIK ini sudah terikat dengan akun Google lain. Hubungi Manajer Cabang untuk Reset Email jika ingin mengganti akun.'
            );
            return;
          }

          const resolvedName = found.name.toUpperCase();
          const resolvedPos = found.position || jabatan;
          const isRegisteredTamu = isTamuPosition(resolvedPos);
          if (jabatan === 'TAMU' && !isRegisteredTamu) {
            setErrorMsg(
              `Login gagal. Bagian yang tidak cocok: Jabatan. NIK dan Nama ini terdaftar sebagai ${resolvedPos}, bukan TAMU.`
            );
            return;
          }
          if (jabatan !== 'TAMU' && isRegisteredTamu) {
            setErrorMsg(
              'Login gagal. Bagian yang tidak cocok: Jabatan. NIK dan Nama ini terdaftar sebagai TAMU, silakan pilih jabatan TAMU.'
            );
            return;
          }
          const resolvedAccess: 'FULL' | 'SELECTED' =
            isMsaOrFsaPosition(resolvedPos) ||
            isAsmenPosition(resolvedPos) ||
            isRegisteredTamu ||
            found.accessMode === 'FULL'
              ? 'FULL'
              : 'SELECTED';
          const foundAssigned = String(found.assignedStaff || '').trim();
          const resolvedAssigned =
            resolvedAccess === 'FULL'
              ? 'ALL'
              : foundAssigned && foundAssigned.toUpperCase() !== 'ALL'
              ? foundAssigned
              : resolvedName;

          onAccessLoginSuccess({
            nik: resolvedNik,
            name: resolvedName,
            email: cleanEmail,
            position: isRegisteredTamu ? 'TAMU' : resolvedPos,
            accessMode: resolvedAccess,
            assignedStaff: resolvedAssigned,
            isOwner: false,
            savedSession: found.savedSession !== false,
          });
          return;
        }
      }

      // Final diagnostic: tell the user specifically whether NIK, Nama Staf, Email, or Kode Akses did not match
      const [dirByEmail, emailIdx] = await Promise.all([
        findStaffDirectoryByEmailInCloud(cleanEmail).catch(() => null),
        checkGoogleEmailIndexInCloud(cleanEmail).catch(() => null),
      ]);

      if (dirByEmail) {
        const nikMatches =
          normalizeNikText(dirByEmail.nik) === normalizeNikText(cleanNik);
        const nameMatches =
          normalizeIdentityText(dirByEmail.name) ===
          normalizeIdentityText(cleanName);
        const mismatches: string[] = [];
        if (!nikMatches) mismatches.push('NIK');
        if (!nameMatches) mismatches.push('Nama Staf');
        if ((jabatan === 'TAMU') !== isTamuPosition(dirByEmail.position)) {
          mismatches.push('Jabatan');
        }
        if (!codeValid) mismatches.push('Kode Akses');
        if (mismatches.length === 0) mismatches.push('NIK', 'Nama Staf');
        setErrorMsg(
          `Login gagal. Bagian yang tidak cocok: ${mismatches.join(', ')}. Akun Google ${cleanEmail} terdaftar untuk profil staf dengan ${mismatches.join(' dan ')} yang berbeda.`
        );
        return;
      }

      if (emailIdx) {
        const mismatches: string[] = ['NIK', 'Nama Staf'];
        if (!codeValid) mismatches.push('Kode Akses');
        setErrorMsg(
          `Login gagal. Bagian yang tidak cocok: ${mismatches.join(', ')}. NIK "${cleanNik}" tidak ditemukan atau akun Google ${cleanEmail} sudah terikat pada profil staf lain.`
        );
        return;
      }

      const normNik = normalizeNikText(cleanNik);
      const normName = normalizeIdentityText(cleanName);
      const localByNik =
        staffList.find((st) => normalizeNikText(st.nik) === normNik) ||
        cloudMembers.find((m) => normalizeNikText(m.nik) === normNik);
      const localByName =
        staffList.find((st) => normalizeIdentityText(st.name) === normName) ||
        cloudMembers.find((m) => normalizeIdentityText(m.name) === normName);

      const mismatches: string[] = [];
      if (localByNik && normalizeIdentityText(localByNik.name) !== normName) {
        mismatches.push('Nama Staf');
      } else if (localByName && normalizeNikText(localByName.nik) !== normNik) {
        mismatches.push('NIK');
      } else {
        mismatches.push('NIK', 'Nama Staf');
      }
      if (!codeValid) mismatches.push('Kode Akses');

      setErrorMsg(
        `Login gagal. Bagian yang tidak cocok: ${mismatches.join(', ')}. Periksa kembali data Anda atau minta Manajer Cabang menjalankan "Perbaiki Indeks Login".`
      );
    } catch (err) {
      console.error('Access login error:', err);
      setErrorMsg(
        jabatan === 'MANAJER'
          ? MANAGER_LOGIN_FAILED_MSG
          : STAFF_LOGIN_FAILED_MSG
      );
    } finally {
      setSubmitting(false);
    }
  };

  return (
    <div className="min-h-screen flex flex-col justify-between bg-[#F4F6F7] px-4 py-8">
      <div className="flex-1 flex items-center justify-center">
        <div className="w-full max-w-md bg-white rounded-3xl border border-slate-200 overflow-hidden animate-view">
          {/* Header Brand */}
          <div className="bg-[#0f5c63] px-6 py-6 text-white text-center space-y-2">
            <img
              src="/assets/my-branch-logo-header.png"
              alt="Logo MY BRANCH"
              className="w-16 h-16 mx-auto object-contain"
            />
            <div>
              <h1 className="text-xl font-extrabold tracking-tight">
                MY BRANCH
              </h1>
            </div>
          </div>

          {/* Mode Switcher: Daftar Cabang vs Login */}
          <div className="px-6 pt-5 pb-1">
            <div className="grid grid-cols-2 p-1 rounded-xl bg-slate-100 border border-slate-200">
              <button
                type="button"
                onClick={() => {
                  setAuthMode('REGISTER');
                  setErrorMsg(null);
                  setInfoMsg(null);
                }}
                className={`py-2 px-3 rounded-lg text-xs font-bold inline-flex items-center justify-center gap-1.5 transition-all cursor-pointer ${
                  authMode === 'REGISTER'
                    ? 'bg-[#0f5c63] text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <UserPlus className="w-3.5 h-3.5" />
                <span>Daftar</span>
              </button>
              <button
                type="button"
                onClick={() => {
                  setAuthMode('LOGIN');
                  setErrorMsg(null);
                  setInfoMsg(null);
                }}
                className={`py-2 px-3 rounded-lg text-xs font-bold inline-flex items-center justify-center gap-1.5 transition-all cursor-pointer ${
                  authMode === 'LOGIN'
                    ? 'bg-[#0f5c63] text-white shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <LogIn className="w-3.5 h-3.5" />
                <span>Login</span>
              </button>
            </div>
          </div>

          {authMode === 'REGISTER' ? (
            <form onSubmit={handleRegisterSubmit} className="p-6 pt-4 space-y-4">
              <div className="pb-1 border-b border-slate-100">
                <h2 className="text-base font-extrabold text-slate-900">
                  Daftar Cabang Baru
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Daftarkan Pemilik / Manajer Cabang dan Kode Akses terlebih
                  dahulu sebelum login
                </p>
              </div>

              {firebaseAuthNotice && (
                <div className="p-3 rounded-xl bg-amber-50 border border-amber-200 text-amber-900 text-xs flex items-start gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-amber-600" />
                  <div className="space-y-0.5 leading-relaxed">
                    <div className="font-bold text-amber-950">
                      {firebaseAuthNotice.title}
                    </div>
                    <div>{firebaseAuthNotice.message}</div>
                  </div>
                </div>
              )}

              {errorMsg && (
                <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-rose-800 text-xs flex items-start gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-rose-600" />
                  <span className="leading-relaxed font-semibold">
                    {errorMsg}
                  </span>
                </div>
              )}

              {infoMsg && (
                <div className="p-3 rounded-xl bg-teal-50 border border-teal-200 text-teal-900 text-xs flex items-start gap-2">
                  <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5 text-[#0f5c63]" />
                  <span className="leading-relaxed">{infoMsg}</span>
                </div>
              )}

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Nama Pemilik / Manajer Cabang
                </label>
                <input
                  type="text"
                  value={regName}
                  onChange={(e) => {
                    setRegName(e.target.value);
                    if (errorMsg) setErrorMsg(null);
                  }}
                  placeholder="Masukkan nama lengkap pemilik cabang"
                  autoComplete="name"
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-[#0f5c63] outline-none bg-white"
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  NIK Pemilik
                </label>
                <input
                  type="text"
                  value={regNik}
                  onChange={(e) => {
                    setRegNik(e.target.value);
                    if (errorMsg) setErrorMsg(null);
                  }}
                  placeholder="Contoh: 000000/2026"
                  autoComplete="off"
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-[#0f5c63] outline-none bg-white font-mono"
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Nama Cabang <span className="font-normal text-slate-400">(Opsional)</span>
                </label>
                <input
                  type="text"
                  value={regBranchName}
                  onChange={(e) => {
                    setRegBranchName(e.target.value);
                    if (errorMsg) setErrorMsg(null);
                  }}
                  placeholder="Contoh: Batu Licin"
                  maxLength={120}
                  autoComplete="organization"
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-[#0f5c63] outline-none bg-white"
                />
              </div>

              <div className="space-y-2">
                <label className="block text-xs font-bold text-slate-700">
                  Email Pemilik (Akun Google)
                </label>
                <input
                  type="email"
                  value={regEmail}
                  onChange={(e) => {
                    setRegEmail(e.target.value);
                    if (errorMsg) setErrorMsg(null);
                  }}
                  placeholder="nama@gmail.com"
                  autoComplete="email"
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-[#0f5c63] outline-none bg-white"
                />
                {cloudUserEmail ? (
                  <div className="w-full px-3 py-2 rounded-xl border border-teal-200 bg-teal-50/70 flex items-center justify-between gap-2">
                    <div className="min-w-0 flex items-center gap-2">
                      <CheckCircle2 className="w-4 h-4 text-[#0f5c63] shrink-0" />
                      <div className="min-w-0">
                        <div className="text-[11px] font-bold text-[#0f5c63]">
                          Akun Google Terhubung
                        </div>
                        <div className="text-xs font-semibold text-slate-800 truncate">
                          {cloudUserEmail}
                        </div>
                      </div>
                    </div>
                    <button
                      type="button"
                      disabled={connectingGoogle || registering}
                      onClick={() => void handleConnectGoogleClick(true)}
                      className="px-2.5 py-1.5 rounded-lg bg-white border border-teal-200 hover:bg-teal-50 text-[#0f5c63] text-[11px] font-bold shrink-0 cursor-pointer disabled:opacity-60"
                    >
                      {connectingGoogle ? 'Memuat...' : 'Ganti'}
                    </button>
                  </div>
                ) : (
                  <button
                    type="button"
                    disabled={connectingGoogle || registering}
                    onClick={() => void handleConnectGoogleClick(true)}
                    className="w-full py-2 px-3.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 hover:border-[#0f5c63] text-slate-800 font-bold text-xs inline-flex items-center justify-center gap-2 transition-colors cursor-pointer disabled:opacity-60"
                  >
                    <svg
                      className="w-4 h-4 shrink-0"
                      viewBox="0 0 24 24"
                      aria-hidden="true"
                    >
                      <path
                        fill="#4285F4"
                        d="M23.745 12.27c0-.7-.06-1.4-.19-2.07H12v4.51h6.6c-.29 1.52-1.14 2.82-2.4 3.68v3.05h3.88c2.27-2.09 3.665-5.17 3.665-9.17z"
                      />
                      <path
                        fill="#34A853"
                        d="M12 24c3.24 0 5.95-1.08 7.93-2.91l-3.88-3.05c-1.08.72-2.45 1.16-4.05 1.16-3.12 0-5.77-2.11-6.72-4.96H1.29v3.14C3.26 21.3 7.31 24 12 24z"
                      />
                      <path
                        fill="#FBBC05"
                        d="M5.28 14.24c-.24-.72-.38-1.49-.38-2.24s.14-1.52.38-2.24V6.62H1.29C.47 8.24 0 10.06 0 12s.47 3.76 1.29 5.38l3.99-3.14z"
                      />
                      <path
                        fill="#EA4335"
                        d="M12 4.75c1.77 0 3.35.61 4.6 1.8l3.42-3.42C17.95 1.19 15.24 0 12 0 7.31 0 3.26 2.7 1.29 6.62l3.99 3.14c.95-2.85 3.6-4.96 6.72-4.96z"
                      />
                    </svg>
                    <span>
                      {connectingGoogle
                        ? 'Menghubungkan Google...'
                        : 'Hubungkan Akun Google (Otomatis Isi Email)'}
                    </span>
                  </button>
                )}
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Kode Akses Cabang Baru
                </label>
                <input
                  type="text"
                  value={regAccessCode}
                  onChange={(e) => {
                    setRegAccessCode(e.target.value.toUpperCase());
                    if (errorMsg) setErrorMsg(null);
                  }}
                  placeholder="Minimal 3 karakter, contoh: CBG2026"
                  autoComplete="off"
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-[#0f5c63] outline-none bg-white font-mono tracking-wider uppercase"
                />
              </div>

              <button
                type="submit"
                disabled={registering}
                className="w-full py-3 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-60 text-white font-bold text-sm inline-flex items-center justify-center gap-2 transition-colors cursor-pointer"
              >
                <UserPlus className="w-4 h-4" />
                <span>
                  {registering ? 'Mendaftarkan Cabang...' : 'Daftar & Lanjut ke Login'}
                </span>
              </button>

              <p className="text-center text-[11px] text-slate-500">
                Sudah punya akun cabang atau staf terdaftar?{' '}
                <button
                  type="button"
                  onClick={() => {
                    setAuthMode('LOGIN');
                    setErrorMsg(null);
                    setInfoMsg(null);
                  }}
                  className="font-bold text-[#0f5c63] hover:underline cursor-pointer"
                >
                  Langsung Login
                </button>
              </p>
            </form>
          ) : (
            <form onSubmit={handleSubmit} className="p-6 pt-4 space-y-4">
              <div className="pb-1 border-b border-slate-100">
                <h2 className="text-base font-extrabold text-slate-900">
                  Login
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Masukkan identitas resmi cabang dan Kode Akses dari Manajer Anda
                </p>
              </div>

              {firebaseAuthNotice && (
                <div className="p-3 rounded-xl bg-amber-50 border border-amber-200 text-amber-900 text-xs flex items-start gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-amber-600" />
                  <div className="space-y-0.5 leading-relaxed">
                    <div className="font-bold text-amber-950">
                      {firebaseAuthNotice.title}
                    </div>
                    <div>{firebaseAuthNotice.message}</div>
                  </div>
                </div>
              )}

              {errorMsg && (
                <div className="p-3 rounded-xl bg-rose-50 border border-rose-200 text-rose-800 text-xs flex items-start gap-2">
                  <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-rose-600" />
                  <span className="leading-relaxed font-semibold">{errorMsg}</span>
                </div>
              )}

              {infoMsg && (
                <div className="p-3 rounded-xl bg-teal-50 border border-teal-200 text-teal-900 text-xs flex items-start gap-2">
                  <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5 text-[#0f5c63]" />
                  <span className="leading-relaxed">{infoMsg}</span>
                </div>
              )}

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  NIK
                </label>
                <input
                  type="text"
                  value={nik}
                  onChange={(e) => {
                    setNik(e.target.value);
                    if (errorMsg) setErrorMsg(null);
                  }}
                  placeholder="Contoh: 000000/2000"
                  autoComplete="off"
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-[#0f5c63] outline-none bg-white font-mono"
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Nama Staf
                </label>
                <input
                  type="text"
                  value={name}
                  onChange={(e) => {
                    setName(e.target.value);
                    if (errorMsg) setErrorMsg(null);
                  }}
                  placeholder="Masukkan nama lengkap sesuai daftar cabang"
                  autoComplete="name"
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-[#0f5c63] outline-none bg-white"
                />
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Jabatan
                </label>
                <select
                  value={jabatan}
                  onChange={(e) => {
                    const val = e.target.value;
                    if (
                      val === 'MANAJER' ||
                      val === 'ASMEN' ||
                      val === 'MSA/FSA' ||
                      val === 'STAF LAPANG' ||
                      val === 'TAMU'
                    ) {
                      setJabatan(val);
                    }
                    if (errorMsg) setErrorMsg(null);
                  }}
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-[#0f5c63] outline-none bg-white font-semibold text-slate-800"
                >
                  <option value="MANAJER">MANAJER</option>
                  <option value="ASMEN">ASMEN</option>
                  <option value="MSA/FSA">MSA/FSA</option>
                  <option value="STAF LAPANG">STAF LAPANG</option>
                  <option value="TAMU">TAMU</option>
                </select>
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Akun Google
                </label>
                {cloudUserEmail ? (
                  <div className="w-full px-3.5 py-2.5 rounded-xl border border-teal-200 bg-teal-50/70 flex items-center justify-between gap-2">
                    <div className="min-w-0 flex items-center gap-2">
                      <CheckCircle2 className="w-4 h-4 text-[#0f5c63] shrink-0" />
                      <div className="min-w-0">
                        <div className="text-[11px] font-bold text-[#0f5c63]">
                          Akun Google Terhubung &amp; Terverifikasi
                        </div>
                        <div className="text-xs font-semibold text-slate-800 truncate">
                          {cloudUserEmail}
                        </div>
                      </div>
                    </div>
                    <button
                      type="button"
                      disabled={connectingGoogle || submitting}
                      onClick={() => void handleConnectGoogleClick(false)}
                      className="px-2.5 py-1.5 rounded-lg bg-white border border-teal-200 hover:bg-teal-50 text-[#0f5c63] text-[11px] font-bold shrink-0 cursor-pointer disabled:opacity-60"
                    >
                      {connectingGoogle ? 'Memuat...' : 'Ganti'}
                    </button>
                  </div>
                ) : (
                  <div className="space-y-2">
                    <button
                      type="button"
                      disabled={connectingGoogle || submitting}
                      onClick={() => void handleConnectGoogleClick(false)}
                      className="w-full py-2.5 px-3.5 rounded-xl border border-slate-300 bg-white hover:bg-slate-50 hover:border-[#0f5c63] text-slate-800 font-bold text-sm inline-flex items-center justify-center gap-2.5 transition-colors cursor-pointer disabled:opacity-60"
                    >
                      <svg
                        className="w-4 h-4 shrink-0"
                        viewBox="0 0 24 24"
                        aria-hidden="true"
                      >
                        <path
                          fill="#4285F4"
                          d="M23.745 12.27c0-.7-.06-1.4-.19-2.07H12v4.51h6.6c-.29 1.52-1.14 2.82-2.4 3.68v3.05h3.88c2.27-2.09 3.665-5.17 3.665-9.17z"
                        />
                        <path
                          fill="#34A853"
                          d="M12 24c3.24 0 5.95-1.08 7.93-2.91l-3.88-3.05c-1.08.72-2.45 1.16-4.05 1.16-3.12 0-5.77-2.11-6.72-4.96H1.29v3.14C3.26 21.3 7.31 24 12 24z"
                        />
                        <path
                          fill="#FBBC05"
                          d="M5.28 14.24c-.24-.72-.38-1.49-.38-2.24s.14-1.52.38-2.24V6.62H1.29C.47 8.24 0 10.06 0 12s.47 3.76 1.29 5.38l3.99-3.14z"
                        />
                        <path
                          fill="#EA4335"
                          d="M12 4.75c1.77 0 3.35.61 4.6 1.8l3.42-3.42C17.95 1.19 15.24 0 12 0 7.31 0 3.26 2.7 1.29 6.62l3.99 3.14c.95-2.85 3.6-4.96 6.72-4.96z"
                        />
                      </svg>
                      <span>
                        {connectingGoogle
                          ? 'Menghubungkan Google...'
                          : 'Hubungkan / Login dengan Google'}
                      </span>
                    </button>

                    {(!firebaseConfigured ||
                      allowLocalEmailFallback ||
                      (typeof navigator !== 'undefined' && !navigator.onLine)) && (
                      <div className="pt-1">
                        <label className="block text-[11px] font-bold text-slate-600 mb-1">
                          Email Akun Terdaftar (Mode Lokal / Fallback Firebase)
                        </label>
                        <input
                          type="email"
                          value={fallbackEmail}
                          onChange={(e) => {
                            setFallbackEmail(e.target.value);
                            if (errorMsg) setErrorMsg(null);
                          }}
                          placeholder="nama@gmail.com"
                          autoComplete="email"
                          className="w-full text-sm px-3.5 py-2 rounded-xl border border-amber-300 focus:border-[#0f5c63] outline-none bg-amber-50/40"
                        />
                      </div>
                    )}
                  </div>
                )}

                {jabatan === 'MANAJER' && isBootstrapAdminConnected && (
                  <div className="mt-2 p-3 rounded-xl bg-teal-50 border border-teal-200 space-y-2">
                    <div className="text-[11px] font-bold text-[#0f5c63] leading-relaxed">
                      Akun Google Admin Utama terverifikasi. Jika lupa email
                      Manajer sebelumnya, klik tombol di bawah untuk memulihkan
                      ikatan email dan masuk ke Mode Manajer.
                    </div>
                    <button
                      type="button"
                      disabled={resettingManagerEmail || submitting}
                      onClick={() => void handleBootstrapManagerReset()}
                      className="w-full py-2 px-3 rounded-lg bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-60 text-white text-xs font-bold transition-colors cursor-pointer"
                    >
                      {resettingManagerEmail
                        ? 'Memulihkan Ikatan Email Manajer...'
                        : 'Pulihkan Email Manajer & Masuk Mode Manajer'}
                    </button>
                  </div>
                )}
              </div>

              <div>
                <label className="block text-xs font-bold text-slate-700 mb-1">
                  Kode Akses
                </label>
                <input
                  type="text"
                  value={accessCode}
                  onChange={(e) => {
                    setAccessCode(e.target.value.toUpperCase());
                    if (errorMsg) setErrorMsg(null);
                  }}
                  placeholder="Masukkan Kode Akses dari Manajer"
                  autoComplete="off"
                  className="w-full text-sm px-3.5 py-2.5 rounded-xl border border-slate-300 focus:border-[#0f5c63] outline-none bg-white font-mono tracking-wider uppercase"
                />
              </div>

              <button
                type="submit"
                disabled={submitting}
                className="w-full py-3 rounded-xl bg-[#0f5c63] hover:bg-[#0b474d] disabled:opacity-60 text-white font-bold text-sm inline-flex items-center justify-center gap-2 transition-colors cursor-pointer"
              >
                <LogIn className="w-4 h-4" />
                <span>{submitting ? 'Memeriksa...' : 'Masuk'}</span>
              </button>
            </form>
          )}
        </div>
      </div>

      <footer className="py-4 px-4 text-center text-xs text-slate-400 font-medium">
        MY BRANCH · Sistem Operasional Cabang
      </footer>
    </div>
  );
}
