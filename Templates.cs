using System;
using System.IO;
using System.Linq;
using System.Windows.Forms;

namespace Suye {
  internal sealed partial class MainForm {
    // Only copy packaged templates. Never interpret a message as a path.
    static readonly string[] Templates = {
      "会议纪要.docx","工作周报.docx","通知公告.docx","收支预算.xlsx","库存清单.xlsx","项目汇报.pptx"
    };

    void CreateFromTemplate(string name) {
      if (!Templates.Contains(name)) throw new InvalidOperationException("找不到此模板。");
      var extension=Path.GetExtension(name);
      using(var picker=new SaveFileDialog {
        Title="从模板新建 · 选择保存位置", FileName=name,
        Filter=extension.Substring(1).ToUpperInvariant()+" 文件|*"+extension,
        DefaultExt=extension.Substring(1), AddExtension=true, RestoreDirectory=true,
        CheckPathExists=true, OverwritePrompt=true
      }) {
        if(picker.ShowDialog(this)!=DialogResult.OK)return;
        var target=picker.FileName;
        var templateDir=Path.Combine(Program.Assets,"templates");
        if(!String.Equals(Path.GetExtension(target),extension,StringComparison.OrdinalIgnoreCase))
          throw new InvalidOperationException("请使用 "+extension+" 扩展名。");
        if(SameDocumentPath(Path.GetDirectoryName(target),templateDir) || docs.Values.Any(d=>SameDocumentPath(d.Source,target)))
          throw new InvalidOperationException("请另选文件名，避免覆盖模板或已打开的文档。");
        using(var stream=File.OpenRead(Path.Combine(templateDir,name)))SaveAtomically(target,stream,null);
        Open(target,"edit");
        MarkCreated(target);
      }
    }
  }
}
