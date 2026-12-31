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
              '在模型设置中选择你用的服务，粘贴 API Key，然后点“连接并开始”。DeepSeek、通义千问、OpenAI、Claude 和 OpenRouter 的地址与模型已经填好。本机模型和其他兼容服务要填写地址和模型 ID，例如 http://127.0.0.1:8001/v1；服务不需要密钥时可以留空。接口格式在“高级设置”里，可选 OpenAI（Chat Completions）或 Claude（Anthropic Messages）。',
              'In Model settings, choose your service, paste its API key, then choose Connect and start. DeepSeek, Qwen, OpenAI, Claude and OpenRouter come with their address and model filled in. A local model or another service needs an address, such as http://127.0.0.1:8001/v1, and a model ID; leave the key empty if it has none. Advanced holds the API format: OpenAI (Chat Completions) or Claude (Anthropic Messages).',
            )}
          </p>
        </li>
        <li>
          <h2>{t('提供上下文', 'Choose the source')}</h2>
          <p>
            {t(
              '不用先选什么：点「发送」时才读取整篇文档的文字和批注、整个工作簿，或整份演示稿的文字和版面，连同你选中的内容。只想发送一部分时，用「+」菜单里的「只看选中的文字」（Word）或「只看选中的单元格」（Excel）。「+」菜单还可以添加参考文件或粘贴文字。文件先在本机解析，发送时才把勾选的内容交给模型；图片理解需另外开启。较旧的 Word 和 Excel 只读取你选中的内容。',
              'Nothing has to be selected. Send reads the text and comments of the whole document, the whole workbook, or the text and layout of the whole deck, along with what you selected. To send only some of it, use Selected text only in Word or Selected cells only in Excel, both in the + menu. The + menu also adds reference files or pasted text. Files are parsed locally, and Send passes only the checked ones to your model. Turn on image analysis separately to include image content. Older versions of Word and Excel read only what you select.',
            )}
          </p>
        </li>
        <li>
          <h2>{t('提问', 'Ask questions')}</h2>
          <p>
            {t(
              '在输入框里直接提问：关于文档、工作簿或演示稿的问题，或者这个插件怎么用。提问只得到回答，文件不会改动。Excel 回答里的合计在本机按全部行计算；提到的单元格和段落可以点。回答之后继续输入，会连同之前的问答一起发送。',
              'Ask right in the box about the document, the workbook or the deck, or about how to use this add-in. A question only gets an answer, and changes nothing. Sums in an answer about a workbook are worked out on this computer from all rows, and the cells and paragraphs an answer names can be clicked. Typing after an answer sends the earlier questions and answers too.',
            )}
          </p>
        </li>
        <li>
          <h2>{t('检查后写入', 'Review and write')}</h2>
          <p>
            {t(
              '直接说要做什么，助手自己决定怎么做，并记得前面说过的话。Word：校对、改写，增加、移动或删除段落，整理标题、列表和表格，写批注；改动写成修订，可以逐处接受或拒绝。Excel：改单元格、加列、整理、排序、汇总、设置格式，做图表和新工作表。PowerPoint：改文字、换版式、加页、复制、移动或删除页面，或做一份新的演示稿；选中几个对象后再说，就只改它们。「思考过程」会写明它读了什么、怎么判断。「先问我」列出改动，由你挑选后应用；「自动编辑」直接修改，在「+」旁边切换。回答下方的「撤销」把这次要求的改动全部还原，Word 里的「接受修订」把它们一起接受。「+」菜单里还有专门的工具：Word 的「写报告…」，Excel 的「写公式…」和「新建表格…」，PowerPoint 的「做一份 PPT」「修改选中的页」「重做选中的页」「数据图表」和「更多工具…」。',
              'Just say what you need. The assistant decides by itself how to do it, and remembers what was said before. In Word it proofreads, rewrites, adds, moves or takes out paragraphs, puts headings, lists and tables in order, and writes comments. Its changes are tracked changes, to accept or reject one by one. In Excel it changes cells, adds columns, cleans up, sorts, sums up, formats, and makes charts and new sheets. In PowerPoint it changes texts, uses new layouts, adds, copies, moves or deletes slides, or makes a new deck; with a few objects selected, only those change. Its thought process shows what it read and how it decided. Ask first lists the changes for you to pick and apply; Auto-edit makes them at once. Switch beside +. Undo under an answer takes back everything that request did, and in Word, Accept changes takes all of it over. The + menu also has tools for one purpose each: Report… in Word, Formula… and Create a table… in Excel, and Make a deck, Change selected slides, Redesign selected slides, Chart and More tools… in PowerPoint.',
            )}
          </p>
        </li>
        <li>
          <h2>{t('接着以前的对话', 'Go on from before')}</h2>
          <p>
            {t(
              '安装到电脑后，再次打开同一个文件时，一周以内的对话会接着显示，助手也记得当时说过和改过什么。更早的对话在「历史对话」里，可以搜索、打开和删除。要求下方的星标把它存为常用要求，之后可以从开始页或「+」菜单里再用；写上“…”，它会先放进输入框等你补全。对话只保留在这台电脑上，90 天没有用过的会自动删除；在「历史对话」里可以关闭。',
              'In the installed app, a file that you open again within a week shows its last conversation, and the assistant knows what was said and changed. Earlier ones are under Conversation history, to be searched, opened and deleted. The star under a request saves it, to be used again from the starters or the + menu; with “…” in it, it waits in the box for you to fill in. Conversations are kept only on this computer, and go by themselves after 90 days without use. You can turn that off under Conversation history.',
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
            '安装版每天从 GitHub 查看一次有没有新版本，不发送与你或文档有关的任何内容。可以在“模型设置”的“关于”中关闭。',
            'The installed app looks on GitHub once a day for a newer version. It sends nothing about you or your documents. You can turn this off in Model settings, under About.',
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
