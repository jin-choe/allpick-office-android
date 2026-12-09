export type LangCode =
  | 'en'
  | 'ko'
  | 'zh'
  | 'ja'
  | 'hi'
  | 'ru'
  | 'es'
  | 'pt'
  | 'vi'
  | 'th';

export interface LanguageOption {
  code: LangCode;
  nativeName: string;
  englishName: string;
  locale: string;
}

export const LANG_STORAGE_KEY = 'allpick_office_lang';

export const SUPPORTED_LANGUAGES: ReadonlyArray<LanguageOption> = [
  { code: 'en', nativeName: 'English', englishName: 'English', locale: 'en-US' },
  { code: 'ko', nativeName: '한국어', englishName: 'Korean', locale: 'ko-KR' },
  { code: 'zh', nativeName: '中文', englishName: 'Chinese', locale: 'zh-CN' },
  { code: 'ja', nativeName: '日本語', englishName: 'Japanese', locale: 'ja-JP' },
  { code: 'hi', nativeName: 'हिन्दी', englishName: 'Hindi', locale: 'hi-IN' },
  { code: 'ru', nativeName: 'Русский', englishName: 'Russian', locale: 'ru-RU' },
  { code: 'es', nativeName: 'Español', englishName: 'Spanish', locale: 'es-ES' },
  { code: 'pt', nativeName: 'Português', englishName: 'Portuguese', locale: 'pt-BR' },
  { code: 'vi', nativeName: 'Tiếng Việt', englishName: 'Vietnamese', locale: 'vi-VN' },
  { code: 'th', nativeName: 'ไทย', englishName: 'Thai', locale: 'th-TH' },
];

const SUPPORTED_CODE_SET = new Set<string>(SUPPORTED_LANGUAGES.map((l) => l.code));

export function isSupportedLang(value: string | null | undefined): value is LangCode {
  return Boolean(value && SUPPORTED_CODE_SET.has(value));
}

function matchNavigatorLang(tag: string | undefined): LangCode | null {
  if (!tag) return null;
  const base = tag.trim().toLowerCase().split(/[-_]/)[0];
  return isSupportedLang(base) ? base : null;
}

export function detectInitialLanguage(): LangCode {
  try {
    const saved = window.localStorage.getItem(LANG_STORAGE_KEY);
    if (isSupportedLang(saved)) return saved;
  } catch {
    // Ignore storage access errors in restricted webviews
  }

  if (typeof navigator !== 'undefined') {
    const candidates = Array.isArray(navigator.languages) && navigator.languages.length > 0
      ? navigator.languages
      : [navigator.language];
    for (const candidate of candidates) {
      const matched = matchNavigatorLang(candidate);
      if (matched) return matched;
    }
  }

  return 'en';
}

export function persistLanguage(lang: LangCode): void {
  try {
    window.localStorage.setItem(LANG_STORAGE_KEY, lang);
  } catch {
    // Ignore storage access errors
  }
  if (typeof document !== 'undefined') {
    document.documentElement.lang = lang;
  }
}

export interface Translations {
  headerSubtitle: string;
  offlineBadge: string;
  removeAds: string;
  proActive: string;
  languagePickerTitle: string;
  languagePickerSubtitle: string;
  openFileCta: string;
  openFileHint: string;
  createNewSection: string;
  wordSub: string;
  excelSub: string;
  pptSub: string;
  sampleSectionTitle: string;
  sampleWord: string;
  sampleExcel: string;
  samplePpt: string;
  samplePdf: string;
  recentFilesTitle: string;
  filterAll: string;
  emptyRecentTitle: string;
  emptyRecentSubtitle: string;
  deleteFromList: string;
  backToHome: string;
  fileNameAria: string;
  modifiedBadge: string;
  save: string;
  saving: string;
  savingDots: string;
  saveAsOrShare: string;
  exitModalTitle: string;
  exitModalBody: string;
  exitSaveAndClose: string;
  exitDiscard: string;
  exitContinue: string;
  proModalTitle: string;
  proModalSubtitle: string;
  proActiveTitle: string;
  proActiveBody: string;
  proYearlyTitle: string;
  proYearlyBadge: string;
  proYearlySub: string;
  proMonthlyTitle: string;
  proMonthlySub: string;
  proRestore: string;
  close: string;
  defaultDocName: string;
  filePickerDesc: string;
  newDocFilename: string;
  newSheetFilename: string;
  newSlideFilename: string;
  sampleDocFilename: string;
  sampleSheetFilename: string;
  sampleSlideFilename: string;
  samplePdfFilename: string;
  toastUnsupportedFormat: string;
  toastSupportedFormats: string;
  toastBackToExit: string;
  toastCreateFailed: string;
  toastSampleFailed: string;
  toastFileNotFound: string;
  toastDeletedRecent: string;
  toastSaveGenFailed: string;
  toastSaveError: string;
  toastExportGenFailed: string;
  toastExportError: string;
  toastRestoreSuccess: string;
  toastRestoreNone: string;
  timeJustNow: string;
  timeMinutesAgo: string;
  timeHoursAgo: string;
  timeDaysAgo: string;
}

export type TranslationKey = keyof Translations;

export const TRANSLATIONS: Record<LangCode, Translations> = {
  en: {
    headerSubtitle: 'Word · Excel · PowerPoint Editor & PDF Viewer',
    offlineBadge: '100% Offline',
    removeAds: 'Remove Ads',
    proActive: 'PRO Active',
    languagePickerTitle: 'Language',
    languagePickerSubtitle: 'Choose your preferred display language',
    openFileCta: 'Open Office / PDF File',
    openFileHint: 'Open, edit & save .docx · .xlsx · .pptx · View .pdf',
    createNewSection: 'Create New Office File',
    wordSub: 'Documents',
    excelSub: 'Sheets & Formulas',
    pptSub: 'Slides',
    sampleSectionTitle: 'Try Instantly with Sample Files',
    sampleWord: 'Sample Word',
    sampleExcel: 'Sample Excel',
    samplePpt: 'Sample PPT',
    samplePdf: 'Sample PDF',
    recentFilesTitle: 'Recent Files ({count})',
    filterAll: 'All',
    emptyRecentTitle: 'No recent files yet',
    emptyRecentSubtitle: 'Open a file from your device above or try a sample file right away.',
    deleteFromList: 'Remove from list',
    backToHome: 'Home',
    fileNameAria: 'File name',
    modifiedBadge: 'Edited',
    save: 'Save',
    saving: 'Saving',
    savingDots: 'Saving...',
    saveAsOrShare: 'Save As / Share',
    exitModalTitle: 'Save changes?',
    exitModalBody: 'You have unsaved changes in {name}. Save before returning to Home.',
    exitSaveAndClose: 'Save & Close',
    exitDiscard: "Don't Save (Close)",
    exitContinue: 'Keep Editing',
    proModalTitle: 'Remove Ads (Allpick PRO)',
    proModalSubtitle: 'Completely remove banner & interstitial ads',
    proActiveTitle: '✅ Ad-free subscription is active',
    proActiveBody: 'Enjoy a clean, ad-free experience.',
    proYearlyTitle: '1-Year Subscription',
    proYearlyBadge: '50% OFF · BEST',
    proYearlySub: 'Half the monthly rate · Cancel anytime',
    proMonthlyTitle: 'Monthly Subscription',
    proMonthlySub: 'Auto-renews monthly · Cancel anytime',
    proRestore: 'Restore Purchases',
    close: 'Close',
    defaultDocName: 'Document',
    filePickerDesc: 'Office & PDF Files',
    newDocFilename: 'New_Document.docx',
    newSheetFilename: 'New_Spreadsheet.xlsx',
    newSlideFilename: 'New_Presentation.pptx',
    sampleDocFilename: 'Sample_Meeting_Notes.docx',
    sampleSheetFilename: 'Sample_Expenses.xlsx',
    sampleSlideFilename: 'Sample_Presentation.pptx',
    samplePdfFilename: 'Sample_Guide.pdf',
    toastUnsupportedFormat: 'Unsupported file format. (.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: 'Supported formats: .docx, .xlsx, .pptx, .pdf',
    toastBackToExit: 'Press back again to exit.',
    toastCreateFailed: 'Failed to create a new document.',
    toastSampleFailed: 'Failed to generate sample file.',
    toastFileNotFound: 'File not found.',
    toastDeletedRecent: 'Removed from recent files.',
    toastSaveGenFailed: 'Failed to generate file data to save.',
    toastSaveError: 'An error occurred while saving.',
    toastExportGenFailed: 'Failed to generate file data to export.',
    toastExportError: 'An error occurred while exporting.',
    toastRestoreSuccess: 'Ad-free subscription restored!',
    toastRestoreNone: 'No active subscription found to restore.',
    timeJustNow: 'Just now',
    timeMinutesAgo: '{n}m ago',
    timeHoursAgo: '{n}h ago',
    timeDaysAgo: '{n}d ago',
  },

  ko: {
    headerSubtitle: 'Word · Excel · PowerPoint 편집 & PDF 뷰어',
    offlineBadge: '100% 오프라인',
    removeAds: '광고 없애기',
    proActive: 'PRO 적용중',
    languagePickerTitle: '언어 선택',
    languagePickerSubtitle: '앱에서 사용할 언어를 선택하세요',
    openFileCta: '오피스 / PDF 파일 열기',
    openFileHint: '.docx · .xlsx · .pptx 열기/수정/다시 저장 · .pdf 뷰어 지원',
    createNewSection: '새 오피스 파일 만들기',
    wordSub: '문서 작성',
    excelSub: '표·수식',
    pptSub: '슬라이드',
    sampleSectionTitle: '샘플 파일로 바로 테스트하기',
    sampleWord: '샘플 Word',
    sampleExcel: '샘플 Excel',
    samplePpt: '샘플 PPT',
    samplePdf: '샘플 PDF',
    recentFilesTitle: '최근 파일 ({count})',
    filterAll: '전체',
    emptyRecentTitle: '최근 열어본 파일이 없습니다',
    emptyRecentSubtitle: '위에서 기기 파일을 열거나 샘플 파일로 바로 체험해 보세요.',
    deleteFromList: '목록에서 삭제',
    backToHome: '홈으로',
    fileNameAria: '파일 이름',
    modifiedBadge: '수정됨',
    save: '저장',
    saving: '저장 중',
    savingDots: '저장 중...',
    saveAsOrShare: '다른 이름으로 저장 / 공유',
    exitModalTitle: '변경사항을 저장할까요?',
    exitModalBody: '{name}에 저장하지 않은 수정 내용이 있습니다. 저장한 뒤 앱 홈으로 돌아갈 수 있습니다.',
    exitSaveAndClose: '저장 후 닫기',
    exitDiscard: '저장 안 함 (그냥 닫기)',
    exitContinue: '계속 편집',
    proModalTitle: '광고 없애기 (Allpick PRO)',
    proModalSubtitle: '배너 · 사용 전/후 전면 광고 완전 제거',
    proActiveTitle: '✅ 광고 제거 구독이 적용 중입니다',
    proActiveBody: '모든 광고 없이 쾌적하게 이용하실 수 있습니다.',
    proYearlyTitle: '1년 구독',
    proYearlyBadge: '50% 할인 · BEST',
    proYearlySub: '월 ₩2,500 수준 · 언제든 해지 가능',
    proMonthlyTitle: '월간 구독',
    proMonthlySub: '매월 자동 갱신 · 언제든 해지 가능',
    proRestore: '구독 복원',
    close: '닫기',
    defaultDocName: '문서',
    filePickerDesc: 'Office & PDF 파일',
    newDocFilename: '새_문서.docx',
    newSheetFilename: '새_스프레드시트.xlsx',
    newSlideFilename: '새_프레젠테이션.pptx',
    sampleDocFilename: '샘플_회의록.docx',
    sampleSheetFilename: '샘플_지출내역.xlsx',
    sampleSlideFilename: '샘플_발표자료.pptx',
    samplePdfFilename: '샘플_안내문서.pdf',
    toastUnsupportedFormat: '지원하지 않는 파일 형식입니다. (.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: '지원 형식: .docx, .xlsx, .pptx, .pdf',
    toastBackToExit: '한 번 더 뒤로가기를 누르면 앱이 종료됩니다.',
    toastCreateFailed: '새 문서를 생성하지 못했습니다.',
    toastSampleFailed: '샘플 생성 중 오류가 발생했습니다.',
    toastFileNotFound: '파일을 찾을 수 없습니다.',
    toastDeletedRecent: '최근 목록에서 삭제했습니다.',
    toastSaveGenFailed: '저장할 데이터를 생성하지 못했습니다.',
    toastSaveError: '저장 중 오류가 발생했습니다.',
    toastExportGenFailed: '내보낼 데이터를 생성하지 못했습니다.',
    toastExportError: '내보내기 중 오류가 발생했습니다.',
    toastRestoreSuccess: '광고 제거 구독이 복원되었습니다!',
    toastRestoreNone: '복원할 활성 구독이 없습니다.',
    timeJustNow: '방금 전',
    timeMinutesAgo: '{n}분 전',
    timeHoursAgo: '{n}시간 전',
    timeDaysAgo: '{n}일 전',
  },

  zh: {
    headerSubtitle: 'Word · Excel · PowerPoint 编辑与 PDF 阅读器',
    offlineBadge: '100% 离线',
    removeAds: '去除广告',
    proActive: 'PRO 已激活',
    languagePickerTitle: '选择语言',
    languagePickerSubtitle: '选择应用显示语言',
    openFileCta: '打开 Office / PDF 文件',
    openFileHint: '支持打开/编辑/保存 .docx · .xlsx · .pptx · 支持 .pdf 阅读',
    createNewSection: '新建 Office 文件',
    wordSub: '文档编辑',
    excelSub: '表格·公式',
    pptSub: '幻灯片',
    sampleSectionTitle: '使用示例文件快速体验',
    sampleWord: '示例 Word',
    sampleExcel: '示例 Excel',
    samplePpt: '示例 PPT',
    samplePdf: '示例 PDF',
    recentFilesTitle: '最近文件 ({count})',
    filterAll: '全部',
    emptyRecentTitle: '暂无最近打开的文件',
    emptyRecentSubtitle: '从上方打开设备文件，或点击示例文件立即体验。',
    deleteFromList: '从列表中移除',
    backToHome: '返回首页',
    fileNameAria: '文件名',
    modifiedBadge: '已修改',
    save: '保存',
    saving: '保存中',
    savingDots: '保存中...',
    saveAsOrShare: '另存为 / 分享',
    exitModalTitle: '是否保存更改？',
    exitModalBody: '{name} 有未保存的修改。您可以保存后再返回首页。',
    exitSaveAndClose: '保存并关闭',
    exitDiscard: '不保存（直接关闭）',
    exitContinue: '继续编辑',
    proModalTitle: '去除广告 (Allpick PRO)',
    proModalSubtitle: '彻底移除横幅及插屏广告',
    proActiveTitle: '✅ 去广告订阅已生效',
    proActiveBody: '畅享纯净无广告的办公体验。',
    proYearlyTitle: '年度订阅',
    proYearlyBadge: '5折优惠 · 推荐',
    proYearlySub: '相当于月付半价 · 随时可取消',
    proMonthlyTitle: '月度订阅',
    proMonthlySub: '每月自动续订 · 随时可取消',
    proRestore: '恢复购买',
    close: '关闭',
    defaultDocName: '文档',
    filePickerDesc: 'Office 与 PDF 文件',
    newDocFilename: '新建文档.docx',
    newSheetFilename: '新建表格.xlsx',
    newSlideFilename: '新建演示文稿.pptx',
    sampleDocFilename: '示例_会议纪要.docx',
    sampleSheetFilename: '示例_费用明细.xlsx',
    sampleSlideFilename: '示例_演示文稿.pptx',
    samplePdfFilename: '示例_使用指南.pdf',
    toastUnsupportedFormat: '不支持的文件格式。(.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: '支持格式：.docx, .xlsx, .pptx, .pdf',
    toastBackToExit: '再按一次返回键退出应用。',
    toastCreateFailed: '无法创建新文档。',
    toastSampleFailed: '生成示例文件时出错。',
    toastFileNotFound: '找不到文件。',
    toastDeletedRecent: '已从最近列表中删除。',
    toastSaveGenFailed: '无法生成待保存的数据。',
    toastSaveError: '保存时发生错误。',
    toastExportGenFailed: '无法生成待导出的数据。',
    toastExportError: '导出时发生错误。',
    toastRestoreSuccess: '已恢复去广告订阅！',
    toastRestoreNone: '未找到可恢复的有效订阅。',
    timeJustNow: '刚刚',
    timeMinutesAgo: '{n}分钟前',
    timeHoursAgo: '{n}小时前',
    timeDaysAgo: '{n}天前',
  },

  ja: {
    headerSubtitle: 'Word・Excel・PowerPoint 編集 & PDF ビューアー',
    offlineBadge: '100% オフライン',
    removeAds: '広告を非表示',
    proActive: 'PRO 適用中',
    languagePickerTitle: '言語を選択',
    languagePickerSubtitle: 'アプリの表示言語を選択してください',
    openFileCta: 'Office / PDF ファイルを開く',
    openFileHint: '.docx・.xlsx・.pptx の閲覧/編集/保存・.pdf 閲覧に対応',
    createNewSection: '新しい Office ファイルを作成',
    wordSub: '文書作成',
    excelSub: '表・数式',
    pptSub: 'スライド',
    sampleSectionTitle: 'サンプルファイルですぐ試す',
    sampleWord: 'サンプル Word',
    sampleExcel: 'サンプル Excel',
    samplePpt: 'サンプル PPT',
    samplePdf: 'サンプル PDF',
    recentFilesTitle: '最近のファイル ({count})',
    filterAll: 'すべて',
    emptyRecentTitle: '最近開いたファイルはありません',
    emptyRecentSubtitle: '上から端末のファイルを開くか、サンプルファイルでお試しください。',
    deleteFromList: 'リストから削除',
    backToHome: 'ホームへ',
    fileNameAria: 'ファイル名',
    modifiedBadge: '編集済み',
    save: '保存',
    saving: '保存中',
    savingDots: '保存中...',
    saveAsOrShare: '別名で保存 / 共有',
    exitModalTitle: '変更を保存しますか？',
    exitModalBody: '{name} に未保存の変更があります。保存してホームに戻ることができます。',
    exitSaveAndClose: '保存して閉じる',
    exitDiscard: '保存せずに閉じる',
    exitContinue: '編集を続ける',
    proModalTitle: '広告を非表示 (Allpick PRO)',
    proModalSubtitle: 'バナーおよび全画面広告を完全に非表示',
    proActiveTitle: '✅ 広告非表示サブスクリプション適用中',
    proActiveBody: 'すべての広告なしで快適にご利用いただけます。',
    proYearlyTitle: '年間プラン',
    proYearlyBadge: '50% OFF・おすすめ',
    proYearlySub: '月額プランの半額相当・いつでも解約可能',
    proMonthlyTitle: '月額プラン',
    proMonthlySub: '毎月自動更新・いつでも解約可能',
    proRestore: '購入を復元',
    close: '閉じる',
    defaultDocName: 'ドキュメント',
    filePickerDesc: 'Office & PDF ファイル',
    newDocFilename: '新規ドキュメント.docx',
    newSheetFilename: '新規スプレッドシート.xlsx',
    newSlideFilename: '新規プレゼンテーション.pptx',
    sampleDocFilename: 'サンプル_議事録.docx',
    sampleSheetFilename: 'サンプル_支出明細.xlsx',
    sampleSlideFilename: 'サンプル_発表資料.pptx',
    samplePdfFilename: 'サンプル_ガイド.pdf',
    toastUnsupportedFormat: '非対応のファイル形式です。(.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: '対応形式: .docx, .xlsx, .pptx, .pdf',
    toastBackToExit: 'もう一度戻るを押すとアプリを終了します。',
    toastCreateFailed: '新しいドキュメントを作成できませんでした。',
    toastSampleFailed: 'サンプルの作成中にエラーが発生しました。',
    toastFileNotFound: 'ファイルが見つかりません。',
    toastDeletedRecent: '最近のリストから削除しました。',
    toastSaveGenFailed: '保存データの生成に失敗しました。',
    toastSaveError: '保存中にエラーが発生しました。',
    toastExportGenFailed: 'エクスポートデータの生成に失敗しました。',
    toastExportError: 'エクスポート中にエラーが発生しました。',
    toastRestoreSuccess: '広告非表示サブスクリプションを復元しました！',
    toastRestoreNone: '復元可能な有効なサブスクリプションがありません。',
    timeJustNow: 'たった今',
    timeMinutesAgo: '{n}分前',
    timeHoursAgo: '{n}時間前',
    timeDaysAgo: '{n}日前',
  },

  hi: {
    headerSubtitle: 'Word · Excel · PowerPoint एडिटर और PDF व्यूअर',
    offlineBadge: '100% ऑफ़लाइन',
    removeAds: 'विज्ञापन हटाएँ',
    proActive: 'PRO सक्रिय',
    languagePickerTitle: 'भाषा चुनें',
    languagePickerSubtitle: 'ऐप की भाषा चुनें',
    openFileCta: 'Office / PDF फ़ाइल खोलें',
    openFileHint: '.docx · .xlsx · .pptx खोलें/संपादित करें/सहेजें · .pdf व्यूअर',
    createNewSection: 'नई Office फ़ाइल बनाएँ',
    wordSub: 'दस्तावेज़',
    excelSub: 'शीट और सूत्र',
    pptSub: 'स्लाइड्स',
    sampleSectionTitle: 'सैंपल फ़ाइलों से तुरंत आज़माएँ',
    sampleWord: 'सैंपल Word',
    sampleExcel: 'सैंपल Excel',
    samplePpt: 'सैंपल PPT',
    samplePdf: 'सैंपल PDF',
    recentFilesTitle: 'हाल की फ़ाइलें ({count})',
    filterAll: 'सभी',
    emptyRecentTitle: 'कोई हालिया फ़ाइल नहीं है',
    emptyRecentSubtitle: 'ऊपर से अपने डिवाइस की फ़ाइल खोलें या सैंपल फ़ाइल आज़माएँ।',
    deleteFromList: 'सूची से हटाएँ',
    backToHome: 'होम',
    fileNameAria: 'फ़ाइल का नाम',
    modifiedBadge: 'संपादित',
    save: 'सहेजें',
    saving: 'सहेज रहे हैं',
    savingDots: 'सहेजा जा रहा है...',
    saveAsOrShare: 'इस रूप में सहेजें / साझा करें',
    exitModalTitle: 'बदलाव सहेजें?',
    exitModalBody: '{name} में बिना सहेजे बदलाव हैं। होम पर लौटने से पहले आप उन्हें सहेज सकते हैं।',
    exitSaveAndClose: 'सहेजें और बंद करें',
    exitDiscard: 'बिना सहेजे बंद करें',
    exitContinue: 'संपादन जारी रखें',
    proModalTitle: 'विज्ञापन हटाएँ (Allpick PRO)',
    proModalSubtitle: 'बैनर और फुल-स्क्रीन विज्ञापन पूरी तरह हटाएँ',
    proActiveTitle: '✅ विज्ञापन-मुक्त सदस्यता सक्रिय है',
    proActiveBody: 'बिना किसी विज्ञापन के आराम से काम करें।',
    proYearlyTitle: '1-वर्ष की सदस्यता',
    proYearlyBadge: '50% छूट · सर्वोत्तम',
    proYearlySub: 'मासिक दर का आधा · कभी भी रद्द करें',
    proMonthlyTitle: 'मासिक सदस्यता',
    proMonthlySub: 'हर महीने स्वतः नवीनीकरण · कभी भी रद्द करें',
    proRestore: 'खरीदारी पुनर्स्थापित करें',
    close: 'बंद करें',
    defaultDocName: 'दस्तावेज़',
    filePickerDesc: 'Office और PDF फ़ाइलें',
    newDocFilename: 'New_Document.docx',
    newSheetFilename: 'New_Spreadsheet.xlsx',
    newSlideFilename: 'New_Presentation.pptx',
    sampleDocFilename: 'Sample_Meeting_Notes.docx',
    sampleSheetFilename: 'Sample_Expenses.xlsx',
    sampleSlideFilename: 'Sample_Presentation.pptx',
    samplePdfFilename: 'Sample_Guide.pdf',
    toastUnsupportedFormat: 'असमर्थित फ़ाइल फ़ॉर्मेट। (.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: 'समर्थित फ़ॉर्मेट: .docx, .xlsx, .pptx, .pdf',
    toastBackToExit: 'ऐप बंद करने के लिए फिर से बैक दबाएँ।',
    toastCreateFailed: 'नई फ़ाइल बनाने में विफल।',
    toastSampleFailed: 'सैंपल फ़ाइल बनाने में त्रुटि हुई।',
    toastFileNotFound: 'फ़ाइल नहीं मिली।',
    toastDeletedRecent: 'हालिया सूची से हटा दिया गया।',
    toastSaveGenFailed: 'सहेजने के लिए डेटा तैयार नहीं हो सका।',
    toastSaveError: 'सहेजते समय त्रुटि हुई।',
    toastExportGenFailed: 'निर्यात के लिए डेटा तैयार नहीं हो सका।',
    toastExportError: 'निर्यात करते समय त्रुटि हुई।',
    toastRestoreSuccess: 'विज्ञापन-मुक्त सदस्यता पुनर्स्थापित हो गई!',
    toastRestoreNone: 'पुनर्स्थापित करने के लिए कोई सक्रिय सदस्यता नहीं मिली।',
    timeJustNow: 'अभी',
    timeMinutesAgo: '{n} मि. पहले',
    timeHoursAgo: '{n} घं. पहले',
    timeDaysAgo: '{n} दि. पहले',
  },

  ru: {
    headerSubtitle: 'Редактор Word · Excel · PowerPoint и PDF-просмотрщик',
    offlineBadge: '100% офлайн',
    removeAds: 'Без рекламы',
    proActive: 'PRO активен',
    languagePickerTitle: 'Выбор языка',
    languagePickerSubtitle: 'Выберите язык интерфейса',
    openFileCta: 'Открыть файл Office / PDF',
    openFileHint: 'Открытие, правка и сохранение .docx · .xlsx · .pptx · Просмотр .pdf',
    createNewSection: 'Создать новый файл Office',
    wordSub: 'Документы',
    excelSub: 'Таблицы и формулы',
    pptSub: 'Слайды',
    sampleSectionTitle: 'Попробуйте на готовых примерах',
    sampleWord: 'Пример Word',
    sampleExcel: 'Пример Excel',
    samplePpt: 'Пример PPT',
    samplePdf: 'Пример PDF',
    recentFilesTitle: 'Недавние файлы ({count})',
    filterAll: 'Все',
    emptyRecentTitle: 'Нет недавних файлов',
    emptyRecentSubtitle: 'Откройте файл с устройства выше или попробуйте готовый пример.',
    deleteFromList: 'Удалить из списка',
    backToHome: 'На главную',
    fileNameAria: 'Имя файла',
    modifiedBadge: 'Изменён',
    save: 'Сохранить',
    saving: 'Сохранение',
    savingDots: 'Сохранение...',
    saveAsOrShare: 'Сохранить как / Поделиться',
    exitModalTitle: 'Сохранить изменения?',
    exitModalBody: 'В файле {name} есть несохранённые изменения. Сохраните их перед выходом.',
    exitSaveAndClose: 'Сохранить и закрыть',
    exitDiscard: 'Не сохранять (закрыть)',
    exitContinue: 'Продолжить редактирование',
    proModalTitle: 'Убрать рекламу (Allpick PRO)',
    proModalSubtitle: 'Полное отключение баннеров и полноэкранной рекламы',
    proActiveTitle: '✅ Подписка без рекламы активна',
    proActiveBody: 'Наслаждайтесь работой без рекламы.',
    proYearlyTitle: 'Годовая подписка',
    proYearlyBadge: '−50% · ВЫГОДНО',
    proYearlySub: 'Вдвое дешевле помесячной · Отмена в любое время',
    proMonthlyTitle: 'Месячная подписка',
    proMonthlySub: 'Автопродление каждый месяц · Отмена в любое время',
    proRestore: 'Восстановить покупки',
    close: 'Закрыть',
    defaultDocName: 'Документ',
    filePickerDesc: 'Файлы Office и PDF',
    newDocFilename: 'New_Document.docx',
    newSheetFilename: 'New_Spreadsheet.xlsx',
    newSlideFilename: 'New_Presentation.pptx',
    sampleDocFilename: 'Sample_Meeting_Notes.docx',
    sampleSheetFilename: 'Sample_Expenses.xlsx',
    sampleSlideFilename: 'Sample_Presentation.pptx',
    samplePdfFilename: 'Sample_Guide.pdf',
    toastUnsupportedFormat: 'Неподдерживаемый формат файла. (.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: 'Поддерживаемые форматы: .docx, .xlsx, .pptx, .pdf',
    toastBackToExit: 'Нажмите «Назад» ещё раз для выхода.',
    toastCreateFailed: 'Не удалось создать новый документ.',
    toastSampleFailed: 'Ошибка при создании примера.',
    toastFileNotFound: 'Файл не найден.',
    toastDeletedRecent: 'Удалено из недавних файлов.',
    toastSaveGenFailed: 'Не удалось подготовить данные для сохранения.',
    toastSaveError: 'Ошибка при сохранении.',
    toastExportGenFailed: 'Не удалось подготовить данные для экспорта.',
    toastExportError: 'Ошибка при экспорте.',
    toastRestoreSuccess: 'Подписка без рекламы восстановлена!',
    toastRestoreNone: 'Активная подписка не найдена.',
    timeJustNow: 'Только что',
    timeMinutesAgo: '{n} мин назад',
    timeHoursAgo: '{n} ч назад',
    timeDaysAgo: '{n} дн назад',
  },

  es: {
    headerSubtitle: 'Editor de Word · Excel · PowerPoint y visor PDF',
    offlineBadge: '100% sin conexión',
    removeAds: 'Quitar anuncios',
    proActive: 'PRO activo',
    languagePickerTitle: 'Idioma',
    languagePickerSubtitle: 'Elige el idioma de la aplicación',
    openFileCta: 'Abrir archivo Office / PDF',
    openFileHint: 'Abre, edita y guarda .docx · .xlsx · .pptx · Visor .pdf',
    createNewSection: 'Crear nuevo archivo Office',
    wordSub: 'Documentos',
    excelSub: 'Hojas y fórmulas',
    pptSub: 'Diapositivas',
    sampleSectionTitle: 'Prueba al instante con archivos de ejemplo',
    sampleWord: 'Ejemplo Word',
    sampleExcel: 'Ejemplo Excel',
    samplePpt: 'Ejemplo PPT',
    samplePdf: 'Ejemplo PDF',
    recentFilesTitle: 'Archivos recientes ({count})',
    filterAll: 'Todos',
    emptyRecentTitle: 'No hay archivos recientes',
    emptyRecentSubtitle: 'Abre un archivo de tu dispositivo arriba o prueba un ejemplo ahora.',
    deleteFromList: 'Quitar de la lista',
    backToHome: 'Inicio',
    fileNameAria: 'Nombre del archivo',
    modifiedBadge: 'Editado',
    save: 'Guardar',
    saving: 'Guardando',
    savingDots: 'Guardando...',
    saveAsOrShare: 'Guardar como / Compartir',
    exitModalTitle: '¿Guardar cambios?',
    exitModalBody: 'Tienes cambios sin guardar en {name}. Puedes guardar antes de volver al inicio.',
    exitSaveAndClose: 'Guardar y cerrar',
    exitDiscard: 'No guardar (cerrar)',
    exitContinue: 'Seguir editando',
    proModalTitle: 'Quitar anuncios (Allpick PRO)',
    proModalSubtitle: 'Elimina por completo los banners y anuncios intersticiales',
    proActiveTitle: '✅ Suscripción sin anuncios activa',
    proActiveBody: 'Disfruta de la app sin ningún anuncio.',
    proYearlyTitle: 'Plan anual',
    proYearlyBadge: '50% DTO. · MEJOR',
    proYearlySub: 'Mitad del precio mensual · Cancela cuando quieras',
    proMonthlyTitle: 'Plan mensual',
    proMonthlySub: 'Renovación mensual automática · Cancela cuando quieras',
    proRestore: 'Restaurar compras',
    close: 'Cerrar',
    defaultDocName: 'Documento',
    filePickerDesc: 'Archivos Office y PDF',
    newDocFilename: 'Nuevo_Documento.docx',
    newSheetFilename: 'Nueva_Hoja.xlsx',
    newSlideFilename: 'Nueva_Presentacion.pptx',
    sampleDocFilename: 'Ejemplo_Notas.docx',
    sampleSheetFilename: 'Ejemplo_Gastos.xlsx',
    sampleSlideFilename: 'Ejemplo_Presentacion.pptx',
    samplePdfFilename: 'Ejemplo_Guia.pdf',
    toastUnsupportedFormat: 'Formato de archivo no compatible. (.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: 'Formatos compatibles: .docx, .xlsx, .pptx, .pdf',
    toastBackToExit: 'Pulsa atrás otra vez para salir.',
    toastCreateFailed: 'No se pudo crear el nuevo documento.',
    toastSampleFailed: 'Error al generar el archivo de ejemplo.',
    toastFileNotFound: 'Archivo no encontrado.',
    toastDeletedRecent: 'Eliminado de archivos recientes.',
    toastSaveGenFailed: 'No se pudieron generar los datos para guardar.',
    toastSaveError: 'Ocurrió un error al guardar.',
    toastExportGenFailed: 'No se pudieron generar los datos para exportar.',
    toastExportError: 'Ocurrió un error al exportar.',
    toastRestoreSuccess: '¡Suscripción sin anuncios restaurada!',
    toastRestoreNone: 'No se encontró ninguna suscripción activa.',
    timeJustNow: 'Ahora mismo',
    timeMinutesAgo: 'Hace {n} min',
    timeHoursAgo: 'Hace {n} h',
    timeDaysAgo: 'Hace {n} d',
  },

  pt: {
    headerSubtitle: 'Editor Word · Excel · PowerPoint e leitor de PDF',
    offlineBadge: '100% offline',
    removeAds: 'Remover anúncios',
    proActive: 'PRO ativo',
    languagePickerTitle: 'Idioma',
    languagePickerSubtitle: 'Escolha o idioma do aplicativo',
    openFileCta: 'Abrir arquivo Office / PDF',
    openFileHint: 'Abra, edite e salve .docx · .xlsx · .pptx · Leitor .pdf',
    createNewSection: 'Criar novo arquivo Office',
    wordSub: 'Documentos',
    excelSub: 'Planilhas e fórmulas',
    pptSub: 'Slides',
    sampleSectionTitle: 'Teste agora com arquivos de exemplo',
    sampleWord: 'Exemplo Word',
    sampleExcel: 'Exemplo Excel',
    samplePpt: 'Exemplo PPT',
    samplePdf: 'Exemplo PDF',
    recentFilesTitle: 'Arquivos recentes ({count})',
    filterAll: 'Todos',
    emptyRecentTitle: 'Nenhum arquivo recente',
    emptyRecentSubtitle: 'Abra um arquivo do seu dispositivo acima ou teste um exemplo agora.',
    deleteFromList: 'Remover da lista',
    backToHome: 'Início',
    fileNameAria: 'Nome do arquivo',
    modifiedBadge: 'Editado',
    save: 'Salvar',
    saving: 'Salvando',
    savingDots: 'Salvando...',
    saveAsOrShare: 'Salvar como / Compartilhar',
    exitModalTitle: 'Salvar alterações?',
    exitModalBody: 'Há alterações não salvas em {name}. Salve antes de voltar ao início.',
    exitSaveAndClose: 'Salvar e fechar',
    exitDiscard: 'Não salvar (fechar)',
    exitContinue: 'Continuar editando',
    proModalTitle: 'Remover anúncios (Allpick PRO)',
    proModalSubtitle: 'Remova todos os banners e anúncios intersticiais',
    proActiveTitle: '✅ Assinatura sem anúncios ativa',
    proActiveBody: 'Aproveite o app sem nenhum anúncio.',
    proYearlyTitle: 'Plano anual',
    proYearlyBadge: '50% OFF · MELHOR',
    proYearlySub: 'Metade do valor mensal · Cancele quando quiser',
    proMonthlyTitle: 'Plano mensal',
    proMonthlySub: 'Renovação mensal automática · Cancele quando quiser',
    proRestore: 'Restaurar compras',
    close: 'Fechar',
    defaultDocName: 'Documento',
    filePickerDesc: 'Arquivos Office e PDF',
    newDocFilename: 'Novo_Documento.docx',
    newSheetFilename: 'Nova_Planilha.xlsx',
    newSlideFilename: 'Nova_Apresentacao.pptx',
    sampleDocFilename: 'Exemplo_Ata.docx',
    sampleSheetFilename: 'Exemplo_Despesas.xlsx',
    sampleSlideFilename: 'Exemplo_Apresentacao.pptx',
    samplePdfFilename: 'Exemplo_Guia.pdf',
    toastUnsupportedFormat: 'Formato de arquivo não suportado. (.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: 'Formatos suportados: .docx, .xlsx, .pptx, .pdf',
    toastBackToExit: 'Pressione voltar novamente para sair.',
    toastCreateFailed: 'Falha ao criar novo documento.',
    toastSampleFailed: 'Erro ao gerar arquivo de exemplo.',
    toastFileNotFound: 'Arquivo não encontrado.',
    toastDeletedRecent: 'Removido dos arquivos recentes.',
    toastSaveGenFailed: 'Falha ao gerar os dados para salvar.',
    toastSaveError: 'Ocorreu um erro ao salvar.',
    toastExportGenFailed: 'Falha ao gerar os dados para exportar.',
    toastExportError: 'Ocorreu um erro ao exportar.',
    toastRestoreSuccess: 'Assinatura sem anúncios restaurada!',
    toastRestoreNone: 'Nenhuma assinatura ativa encontrada.',
    timeJustNow: 'Agora mesmo',
    timeMinutesAgo: 'Há {n} min',
    timeHoursAgo: 'Há {n} h',
    timeDaysAgo: 'Há {n} d',
  },

  vi: {
    headerSubtitle: 'Chỉnh sửa Word · Excel · PowerPoint & Xem PDF',
    offlineBadge: '100% ngoại tuyến',
    removeAds: 'Xóa quảng cáo',
    proActive: 'Đang dùng PRO',
    languagePickerTitle: 'Chọn ngôn ngữ',
    languagePickerSubtitle: 'Chọn ngôn ngữ hiển thị cho ứng dụng',
    openFileCta: 'Mở tệp Office / PDF',
    openFileHint: 'Mở, chỉnh sửa & lưu .docx · .xlsx · .pptx · Xem .pdf',
    createNewSection: 'Tạo tệp Office mới',
    wordSub: 'Văn bản',
    excelSub: 'Bảng tính & công thức',
    pptSub: 'Trang trình bày',
    sampleSectionTitle: 'Thử ngay với tệp mẫu',
    sampleWord: 'Mẫu Word',
    sampleExcel: 'Mẫu Excel',
    samplePpt: 'Mẫu PPT',
    samplePdf: 'Mẫu PDF',
    recentFilesTitle: 'Tệp gần đây ({count})',
    filterAll: 'Tất cả',
    emptyRecentTitle: 'Chưa có tệp nào gần đây',
    emptyRecentSubtitle: 'Mở tệp từ thiết bị ở trên hoặc thử ngay bằng tệp mẫu.',
    deleteFromList: 'Xóa khỏi danh sách',
    backToHome: 'Trang chủ',
    fileNameAria: 'Tên tệp',
    modifiedBadge: 'Đã sửa',
    save: 'Lưu',
    saving: 'Đang lưu',
    savingDots: 'Đang lưu...',
    saveAsOrShare: 'Lưu dưới dạng / Chia sẻ',
    exitModalTitle: 'Lưu thay đổi?',
    exitModalBody: '{name} có thay đổi chưa được lưu. Bạn có thể lưu trước khi quay về trang chủ.',
    exitSaveAndClose: 'Lưu & đóng',
    exitDiscard: 'Không lưu (đóng)',
    exitContinue: 'Tiếp tục chỉnh sửa',
    proModalTitle: 'Xóa quảng cáo (Allpick PRO)',
    proModalSubtitle: 'Loại bỏ hoàn toàn biểu ngữ và quảng cáo xen kẽ',
    proActiveTitle: '✅ Gói không quảng cáo đang hoạt động',
    proActiveBody: 'Trải nghiệm làm việc mượt mà không quảng cáo.',
    proYearlyTitle: 'Gói 1 năm',
    proYearlyBadge: 'GIẢM 50% · TỐT NHẤT',
    proYearlySub: 'Bằng nửa giá gói tháng · Hủy bất cứ lúc nào',
    proMonthlyTitle: 'Gói tháng',
    proMonthlySub: 'Tự động gia hạn hàng tháng · Hủy bất cứ lúc nào',
    proRestore: 'Khôi phục giao dịch',
    close: 'Đóng',
    defaultDocName: 'Tài liệu',
    filePickerDesc: 'Tệp Office & PDF',
    newDocFilename: 'Tai_Lieu_Moi.docx',
    newSheetFilename: 'Bang_Tinh_Moi.xlsx',
    newSlideFilename: 'Trinh_Chieu_Moi.pptx',
    sampleDocFilename: 'Mau_Bien_Ban.docx',
    sampleSheetFilename: 'Mau_Chi_Tieu.xlsx',
    sampleSlideFilename: 'Mau_Trinh_Chieu.pptx',
    samplePdfFilename: 'Mau_Huong_Dan.pdf',
    toastUnsupportedFormat: 'Định dạng tệp không được hỗ trợ. (.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: 'Định dạng hỗ trợ: .docx, .xlsx, .pptx, .pdf',
    toastBackToExit: 'Nhấn quay lại lần nữa để thoát ứng dụng.',
    toastCreateFailed: 'Không thể tạo tài liệu mới.',
    toastSampleFailed: 'Lỗi khi tạo tệp mẫu.',
    toastFileNotFound: 'Không tìm thấy tệp.',
    toastDeletedRecent: 'Đã xóa khỏi danh sách gần đây.',
    toastSaveGenFailed: 'Không thể tạo dữ liệu để lưu.',
    toastSaveError: 'Đã xảy ra lỗi khi lưu.',
    toastExportGenFailed: 'Không thể tạo dữ liệu để xuất.',
    toastExportError: 'Đã xảy ra lỗi khi xuất.',
    toastRestoreSuccess: 'Đã khôi phục gói không quảng cáo!',
    toastRestoreNone: 'Không tìm thấy gói đăng ký đang hoạt động.',
    timeJustNow: 'Vừa xong',
    timeMinutesAgo: '{n} phút trước',
    timeHoursAgo: '{n} giờ trước',
    timeDaysAgo: '{n} ngày trước',
  },

  th: {
    headerSubtitle: 'แก้ไข Word · Excel · PowerPoint และดูไฟล์ PDF',
    offlineBadge: 'ออฟไลน์ 100%',
    removeAds: 'ลบโฆษณา',
    proActive: 'ใช้งาน PRO แล้ว',
    languagePickerTitle: 'เลือกภาษา',
    languagePickerSubtitle: 'เลือกภาษาที่ต้องการแสดงในแอป',
    openFileCta: 'เปิดไฟล์ Office / PDF',
    openFileHint: 'เปิด แก้ไข และบันทึก .docx · .xlsx · .pptx · ดูไฟล์ .pdf',
    createNewSection: 'สร้างไฟล์ Office ใหม่',
    wordSub: 'เอกสาร',
    excelSub: 'ตารางและสูตร',
    pptSub: 'สไลด์',
    sampleSectionTitle: 'ทดลองใช้งานทันทีด้วยไฟล์ตัวอย่าง',
    sampleWord: 'ตัวอย่าง Word',
    sampleExcel: 'ตัวอย่าง Excel',
    samplePpt: 'ตัวอย่าง PPT',
    samplePdf: 'ตัวอย่าง PDF',
    recentFilesTitle: 'ไฟล์ล่าสุด ({count})',
    filterAll: 'ทั้งหมด',
    emptyRecentTitle: 'ยังไม่มีไฟล์ที่เปิดล่าสุด',
    emptyRecentSubtitle: 'เปิดไฟล์จากอุปกรณ์ด้านบน หรือทดลองด้วยไฟล์ตัวอย่างได้เลย',
    deleteFromList: 'ลบออกจากรายการ',
    backToHome: 'หน้าหลัก',
    fileNameAria: 'ชื่อไฟล์',
    modifiedBadge: 'แก้ไขแล้ว',
    save: 'บันทึก',
    saving: 'กำลังบันทึก',
    savingDots: 'กำลังบันทึก...',
    saveAsOrShare: 'บันทึกเป็น / แชร์',
    exitModalTitle: 'บันทึกการเปลี่ยนแปลงหรือไม่?',
    exitModalBody: 'มีการแก้ไขที่ยังไม่ได้บันทึกใน {name} คุณสามารถบันทึกก่อนกลับหน้าหลักได้',
    exitSaveAndClose: 'บันทึกและปิด',
    exitDiscard: 'ไม่บันทึก (ปิดเลย)',
    exitContinue: 'แก้ไขต่อ',
    proModalTitle: 'ลบโฆษณา (Allpick PRO)',
    proModalSubtitle: 'ลบโฆษณาแบนเนอร์และโฆษณาคั่นหน้าทั้งหมด',
    proActiveTitle: '✅ การสมัครสมาชิกลบโฆษณาทำงานอยู่',
    proActiveBody: 'ใช้งานได้อย่างราบรื่นโดยไม่มีโฆษณารบกวน',
    proYearlyTitle: 'แพ็กเกจรายปี',
    proYearlyBadge: 'ลด 50% · คุ้มที่สุด',
    proYearlySub: 'ประหยัดครึ่งหนึ่งจากรายเดือน · ยกเลิกได้ทุกเมื่อ',
    proMonthlyTitle: 'แพ็กเกจรายเดือน',
    proMonthlySub: 'ต่ออายุอัตโนมัติรายเดือน · ยกเลิกได้ทุกเมื่อ',
    proRestore: 'กู้คืนการซื้อ',
    close: 'ปิด',
    defaultDocName: 'เอกสาร',
    filePickerDesc: 'ไฟล์ Office และ PDF',
    newDocFilename: 'New_Document.docx',
    newSheetFilename: 'New_Spreadsheet.xlsx',
    newSlideFilename: 'New_Presentation.pptx',
    sampleDocFilename: 'Sample_Meeting_Notes.docx',
    sampleSheetFilename: 'Sample_Expenses.xlsx',
    sampleSlideFilename: 'Sample_Presentation.pptx',
    samplePdfFilename: 'Sample_Guide.pdf',
    toastUnsupportedFormat: 'ไม่รองรับรูปแบบไฟล์นี้ (.docx, .xlsx, .pptx, .pdf)',
    toastSupportedFormats: 'รูปแบบที่รองรับ: .docx, .xlsx, .pptx, .pdf',
    toastBackToExit: 'กดย้อนกลับอีกครั้งเพื่อออกจากแอป',
    toastCreateFailed: 'ไม่สามารถสร้างเอกสารใหม่ได้',
    toastSampleFailed: 'เกิดข้อผิดพลาดในการสร้างไฟล์ตัวอย่าง',
    toastFileNotFound: 'ไม่พบไฟล์',
    toastDeletedRecent: 'ลบออกจากรายการล่าสุดแล้ว',
    toastSaveGenFailed: 'ไม่สามารถสร้างข้อมูลสำหรับบันทึกได้',
    toastSaveError: 'เกิดข้อผิดพลาดขณะบันทึก',
    toastExportGenFailed: 'ไม่สามารถสร้างข้อมูลสำหรับส่งออกได้',
    toastExportError: 'เกิดข้อผิดพลาดขณะส่งออก',
    toastRestoreSuccess: 'กู้คืนการสมัครสมาชิกลบโฆษณาแล้ว!',
    toastRestoreNone: 'ไม่พบการสมัครสมาชิกที่ใช้งานอยู่',
    timeJustNow: 'เมื่อสักครู่',
    timeMinutesAgo: '{n} นาทีที่แล้ว',
    timeHoursAgo: '{n} ชม. ที่แล้ว',
    timeDaysAgo: '{n} วันที่แล้ว',
  },
};

export function createTranslator(lang: LangCode) {
  const dict = TRANSLATIONS[lang] ?? TRANSLATIONS.en;
  return (key: TranslationKey, params?: Record<string, string | number>): string => {
    let text = dict[key] ?? TRANSLATIONS.en[key];
    if (params) {
      for (const [k, v] of Object.entries(params)) {
        text = text.replace(`{${k}}`, String(v));
      }
    }
    return text;
  };
}

export function formatRelativeTimeLocalized(timestamp: number, lang: LangCode): string {
  const t = createTranslator(lang);
  const diff = Date.now() - timestamp;
  const min = Math.floor(diff / 60000);
  if (min < 1) return t('timeJustNow');
  if (min < 60) return t('timeMinutesAgo', { n: min });
  const hr = Math.floor(min / 60);
  if (hr < 24) return t('timeHoursAgo', { n: hr });
  const days = Math.floor(hr / 24);
  if (days < 7) return t('timeDaysAgo', { n: days });
  const locale = SUPPORTED_LANGUAGES.find((l) => l.code === lang)?.locale ?? 'en-US';
  return new Date(timestamp).toLocaleDateString(locale);
}
