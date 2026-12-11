namespace XdExcelSpotlight
{
    internal static class RibbonXml
    {
        public const string CustomUI = @"
<customUI xmlns=""http://schemas.microsoft.com/office/2009/07/customui"" onLoad=""OnRibbonLoad"">
  <ribbon>
    <tabs>
      <tab idMso=""TabView"">
        <group id=""grpXdSpotlight"" label=""聚光灯"">
          <toggleButton id=""btnAlways""
                        label=""常亮聚光""
                        size=""large""
                        getImage=""GetButtonImage""
                        screentip=""常亮聚光灯""
                        supertip=""点击任意单元格，实时十字高亮所在整行与整列（纯透明浮层，不改原表底色、完整保留 Ctrl+Z 撤销记录）。再次点击可关闭。""
                        getPressed=""GetModePressed""
                        onAction=""OnModeToggle"" />

          <toggleButton id=""btnOnSearch""
                        label=""搜索聚光""
                        size=""large""
                        getImage=""GetButtonImage""
                        screentip=""查找时聚光""
                        supertip=""仅在打开“查找和替换”(Ctrl+F / Ctrl+H) 对话框时开启十字高亮，方便快速定位查找结果。再次点击可关闭。""
                        getPressed=""GetModePressed""
                        onAction=""OnModeToggle"" />

          <separator id=""sepXd1"" />

          <menu id=""mnuColor""
                label=""聚光颜色""
                size=""large""
                getImage=""GetButtonImage""
                screentip=""自定义聚光颜色""
                supertip=""一键切换 6 种护眼配色，或打开系统调色板自由取色。"">
            <button id=""colorBlue""   getImage=""GetButtonImage"" getLabel=""GetPresetColorLabel"" onAction=""OnPresetColorClick"" />
            <button id=""colorGreen""  getImage=""GetButtonImage"" getLabel=""GetPresetColorLabel"" onAction=""OnPresetColorClick"" />
            <button id=""colorYellow"" getImage=""GetButtonImage"" getLabel=""GetPresetColorLabel"" onAction=""OnPresetColorClick"" />
            <button id=""colorPurple"" getImage=""GetButtonImage"" getLabel=""GetPresetColorLabel"" onAction=""OnPresetColorClick"" />
            <button id=""colorPink""   getImage=""GetButtonImage"" getLabel=""GetPresetColorLabel"" onAction=""OnPresetColorClick"" />
            <button id=""colorGray""   getImage=""GetButtonImage"" getLabel=""GetPresetColorLabel"" onAction=""OnPresetColorClick"" />
            <menuSeparator id=""sepColorCustom"" />
            <button id=""btnCustomColor""
                    getImage=""GetButtonImage""
                    getLabel=""GetCustomColorLabel""
                    onAction=""OnCustomColorClick"" />
          </menu>

          <menu id=""mnuOpacity""
                label=""透明度""
                size=""normal""
                getImage=""GetButtonImage""
                screentip=""高亮透明度""
                supertip=""调整聚光灯遮罩的深浅浓度。"">
            <checkBox id=""alpha14"" label=""柔和 (14%)""       getPressed=""GetAlphaChecked"" onAction=""OnAlphaClick"" />
            <checkBox id=""alpha22"" label=""适中 (22%, 默认)"" getPressed=""GetAlphaChecked"" onAction=""OnAlphaClick"" />
            <checkBox id=""alpha34"" label=""醒目 (34%)""       getPressed=""GetAlphaChecked"" onAction=""OnAlphaClick"" />
            <checkBox id=""alpha46"" label=""浓郁 (46%)""       getPressed=""GetAlphaChecked"" onAction=""OnAlphaClick"" />
          </menu>

          <menu id=""mnuAxis""
                label=""高亮方式""
                size=""normal""
                getImage=""GetButtonImage""
                screentip=""高亮方向""
                supertip=""选择十字行列、仅高亮整行，或仅高亮整列。"">
            <checkBox id=""axisBoth"" label=""十字行列 (默认)"" getPressed=""GetAxisChecked"" onAction=""OnAxisClick"" />
            <checkBox id=""axisRow""  label=""仅高亮整行""      getPressed=""GetAxisChecked"" onAction=""OnAxisClick"" />
            <checkBox id=""axisCol""  label=""仅高亮整列""      getPressed=""GetAxisChecked"" onAction=""OnAxisClick"" />
          </menu>

          <toggleButton id=""btnBorder""
                        label=""焦点边框""
                        size=""normal""
                        getImage=""GetButtonImage""
                        screentip=""焦点单元格边框""
                        supertip=""在当前选中的单元格（含合并单元格）周围叠加深色强调边框。""
                        getPressed=""GetBorderPressed""
                        onAction=""OnBorderToggle"" />
        </group>
      </tab>
    </tabs>
  </ribbon>
</customUI>";
    }
}
