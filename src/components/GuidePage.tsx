import { t } from '../i18n';
import { nativeWorkbench } from '../offline/transport';
import { ChevronRight, Download } from '../ui/icons';

const GUIDES =
  'https://kobe8bryant24lakers.github.io/triobridge-ai/assets/TrioBridge-AI-User-Guide-';

/** The user guide: short how-to sections and the illustrated PPTX guides. */
export function GuidePage() {
  // The native window opens no new windows, so web links only appear where they work.
  const web = !nativeWorkbench();
  return (
    <section className="help-page" aria-labelledby="page-title-help">
      {/* The header shows the title; this h1 is for screen readers and focus. */}
      <h1 id="page-title-help" className="sr-only" tabIndex={-1}>
        {t('使用指南', 'User guide')}
      </h1>
      <ol className="help-steps">
        <li>
          <h2>{t('连接模型', 'Connect a model')}</h2>
          <p>
            {t(
              '在模型设置中填写服务地址和模型 ID。使用本机 API 时，按推理服务选择 OpenAI（Chat Completions）或 Claude（Anthropic Messages）。例如，基础地址可以填 http://127.0.0.1:8001/v1。按需填写 API Key，然后点击“连接并保存”。',
              'In Model Settings, enter the service URL and model ID. Choose OpenAI (Chat Completions) or Claude (Anthropic Messages) to match your service. A local base URL might be http://127.0.0.1:8001/v1. Enter an API key if required, then choose Connect and Save.',
            )}
          </p>
        </li>
        <li>
          <h2>{t('提供上下文', 'Choose the source')}</h2>
          <p>
            {t(
              'Word / Excel 中先选中内容，点「发送」时才读取选区；也可以从「+」菜单粘贴文字，Word 还可以添加参考文件。PowerPoint 可从「+」菜单添加参考文件或粘贴文字，「修改选中的页」在发送时读取选中的页。文件先在本机解析，发送时才把勾选的内容交给模型；图片理解需另外开启。',
              'In Word or Excel, select the content first: Send reads the selection. You can also paste text from the + menu, and Word can add reference files. In PowerPoint, add reference files or paste text from the + menu; Change Selected Slides reads the selected slides when you send. Files are parsed locally, and Send passes only the checked ones to your model. Turn on image analysis separately to include image content.',
            )}
          </p>
        </li>
        <li>
          <h2>{t('提问', 'Ask questions')}</h2>
          <p>
            {t(
              '在输入框里直接提问。选中内容后提问，回答就根据选中的内容，消息上会显示读取了什么；没有选中内容时，直接回答，也能解答插件怎么用。PowerPoint 中没有选中文字时，会读取选中幻灯片上的文字。选「对话」时不读取文档。回答之后继续输入即为「追问」，会连同之前的问答一起发送。',
              'Ask right in the box. With something selected, the answer comes from it, and your message shows what was read. With nothing selected, the box answers directly, including how to use this add-in. In PowerPoint, with no text selected, a question reads the text on the selected slides. Chat never reads the document. Typing after an answer is a Follow up, which sends the earlier questions and answers too.',
            )}
          </p>
        </li>
        <li>
          <h2>{t('检查后写入', 'Review and write')}</h2>
          <p>
            {t(
              'Word / Excel 点一个建议或输入要求后发送，结果以卡片显示在对话中；检查后点卡片上的写入按钮即直接写入，可用 Office 撤销。公式要覆盖有内容的单元格或向下填充时，会先确认。PowerPoint 选「做一份 PPT」先看页面规划，点「按规划生成整套 PPT」后，再点「插入当前演示稿末尾」写入；「修改选中的页」检查改动后应用，调整页序、增删或拆分页面会先确认；「+」菜单的「更多工具…」里有页面工具、工作副本和图表工具。Word 报告支持章节和表格；Excel 可写入单个公式，或创建独立的数据工作表。PPT 支持生成带图表的可编辑整稿，也能调整已有页面的文字、样式和位置。',
              "In Word or Excel, choose a suggestion or type a request and send it. The result appears as a card in the conversation. After review, the card's write button writes it at once, and Office Undo reverses it. A formula that would overwrite a filled cell, or fill down, asks first. In PowerPoint, Make a Deck shows a slide plan first; Build deck from plan makes the deck, and Append to current deck writes it. Change Selected Slides lists the changes to review and apply; reordering, adding, splitting or deleting slides asks first. More tools… on the + menu holds Slide tools, Working copy and the Chart builder. Word reports can contain sections and tables. Excel can write a formula or create a worksheet. PowerPoint can generate editable decks with charts or change slide text, style and position.",
            )}
          </p>
        </li>
      </ol>
      <section className="help-section">
        <h2>{t('从桌面 Office 打开', 'Open from desktop Office')}</h2>
        <p>
          {t(
            '支持 Mac 与 Windows，不要求订阅 Microsoft 365。永久授权版 Office 的可用功能由版本和运行环境决定。',
            'Available for desktop Office on Windows and Mac. Available Office features depend on the installed version and runtime. A Microsoft 365 subscription is optional.',
          )}
        </p>
        <p>
          {t(
            'Windows 在“三桥 AI”功能区选择“打开侧边栏”或“打开独立窗口”。Mac 在当前应用的“服务”菜单打开独立窗口，启用内嵌窗格后也可从“我的加载项”打开。 首次读写文档时，macOS 可能请求允许工作台控制该应用。',
            'On Windows, use the TrioBridge AI ribbon to open the pane or a separate window. On Mac, use the Services menu for a standalone window, or My Add-ins after enabling the task pane. macOS may ask permission to control the Office app on first use.',
          )}
        </p>
      </section>
      <section className="help-section">
        <h2>{t('本地模型与隐私', 'Local models and privacy')}</h2>
        <p>
          {t(
            '工作台从安装包读取页面。模型请求发往你设置的 API，本机推理需要先运行你自己的模型。 Word、Excel 和 PowerPoint 共用当前系统账户下的模型列表和选择。',
            'The workbench loads its interface from the installed package. Model requests go to the API you configure. Start your local model server before using it. The three Office apps share the current account’s model list and selection.',
          )}
        </p>
        <p>
          {t(
            '密钥保存在 macOS 钥匙串或 Windows 凭据管理器中。导出配置只包含模型设置。',
            'Keys are stored in macOS Keychain or Windows Credential Manager. Exported profiles contain model settings.',
          )}
        </p>
      </section>
      {web && (
        <section className="help-section">
          <h2>{t('图文指南', 'Illustrated guides')}</h2>
          <ul className="help-links">
            <li>
              <a href={GUIDES + 'zh-CN.pptx'} target="_blank" rel="noreferrer">
                <Download size={16} />
                {t('下载中文版（PPTX）', 'Download the Chinese guide (PPTX)')}
              </a>
            </li>
            <li>
              <a href={GUIDES + 'en.pptx'} target="_blank" rel="noreferrer">
                <Download size={16} />
                {t('下载英文版（PPTX）', 'Download the English guide (PPTX)')}
              </a>
            </li>
            <li>
              <a
                href="https://github.com/kobe8bryant24lakers/triobridge-ai#readme"
                target="_blank"
                rel="noreferrer"
              >
                {t('安装说明与兼容性文档', 'Installation and compatibility')}
                <ChevronRight size={16} />
              </a>
            </li>
          </ul>
        </section>
      )}
    </section>
  );
}
