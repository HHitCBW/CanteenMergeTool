// 独立主题色板与品类配色配置（纯数据，无 DOM 依赖）
window.APP_CATS = ['蔬菜类', '肉类', '米面粮油调料类', '易耗品类', '水果酸奶酒水'];
window.APP_CAT_COLORS = ['#2D8A61', '#C44559', '#C98223', '#6D5BD0', '#2B7CD3'];

window.APP_PALETTES = {
  claude: {
    name: '克劳德暖纸', tag: '暖白护眼纸感',
    light: { bg:'#FAF9F5', surface:'#FFFFFF', stroke:'#E8E5DC', navy:'#1F1E1C', ink:'#262522', muted:'#64615A', accent:'#B85434', onPrimary:'#FFFFFF', softBg:'#F6ECE7', softStroke:'#E9D2C8', softText:'#8C3B21', inputBg:'#FDFCF9', dock:'rgba(255,255,255,.90)', shadow:'0 2px 12px rgba(0,0,0,.04)' },
    dark:  { bg:'#141413', surface:'#1E1D1B', stroke:'#32302C', navy:'#F3F1EA', ink:'#ECEAE2', muted:'#A8A49A', accent:'#E89272', onPrimary:'#230E06', softBg:'#2B221E', softStroke:'#45342D', softText:'#F5BFA9', inputBg:'#181715', dock:'rgba(30,29,27,.90)', shadow:'none' }
  },
  linear: {
    name: 'Linear 极光', tag: '曜石黑 + 靛蓝',
    light: { bg:'#F7F8FA', surface:'#FFFFFF', stroke:'#E2E5EC', navy:'#13151B', ink:'#1C1F26', muted:'#5A6070', accent:'#4F5BD5', onPrimary:'#FFFFFF', softBg:'#EEF0FD', softStroke:'#D3D8FA', softText:'#3640A8', inputBg:'#FAFBFD', dock:'rgba(255,255,255,.90)', shadow:'0 2px 12px rgba(0,0,0,.04)' },
    dark:  { bg:'#08090A', surface:'#121316', stroke:'#242730', navy:'#F4F5F8', ink:'#EAECEF', muted:'#9BA1B0', accent:'#8A96FF', onPrimary:'#0A0D29', softBg:'#191C2B', softStroke:'#2C314D', softText:'#C5CCFF', inputBg:'#0D0E12', dock:'rgba(18,19,22,.90)', shadow:'none' }
  },
  vercel: {
    name: 'Vercel 极简', tag: '极致黑白 OLED',
    light: { bg:'#FAFAFA', surface:'#FFFFFF', stroke:'#E5E5E5', navy:'#000000', ink:'#171717', muted:'#666666', accent:'#111111', onPrimary:'#FFFFFF', softBg:'#F2F2F2', softStroke:'#DADADA', softText:'#171717', inputBg:'#FAFAFA', dock:'rgba(255,255,255,.92)', shadow:'0 2px 12px rgba(0,0,0,.04)' },
    dark:  { bg:'#000000', surface:'#111111', stroke:'#262626', navy:'#FFFFFF', ink:'#EDEDED', muted:'#A1A1A1', accent:'#EDEDED', onPrimary:'#000000', softBg:'#1C1C1C', softStroke:'#333333', softText:'#EDEDED', inputBg:'#0A0A0A', dock:'rgba(17,17,17,.92)', shadow:'none' }
  },
  ocean: {
    name: '深海蓝', tag: '经典清澈海蓝',
    light: { bg:'#F2F4F8', surface:'#FFFFFF', stroke:'#DDE3EC', navy:'#0B2A5B', ink:'#1E2A3B', muted:'#5B6B82', accent:'#2563EB', onPrimary:'#FFFFFF', softBg:'#EAF1FF', softStroke:'#C7D8FA', softText:'#1B438C', inputBg:'#F7F9FC', dock:'rgba(255,255,255,.90)', shadow:'0 2px 12px rgba(0,0,0,.04)' },
    dark:  { bg:'#0B1220', surface:'#151F31', stroke:'#25324A', navy:'#E6EDF7', ink:'#E6EDF7', muted:'#9AA8BD', accent:'#7DA2FF', onPrimary:'#06122B', softBg:'#1B2B4A', softStroke:'#2D4166', softText:'#B9CCFF', inputBg:'#101A2B', dock:'rgba(21,31,49,.90)', shadow:'none' }
  },
  jade: {
    name: '青竹', tag: '沉静墨绿松石',
    light: { bg:'#F1F6F4', surface:'#FFFFFF', stroke:'#D7E6E0', navy:'#0C3B33', ink:'#162B26', muted:'#4F635D', accent:'#0F766E', onPrimary:'#FFFFFF', softBg:'#E3F2ED', softStroke:'#BFDCCF', softText:'#0B5249', inputBg:'#F5F9F7', dock:'rgba(255,255,255,.90)', shadow:'0 2px 12px rgba(0,0,0,.04)' },
    dark:  { bg:'#0A1512', surface:'#12211D', stroke:'#22332D', navy:'#E2F1EA', ink:'#E6F0EA', muted:'#9DB3AA', accent:'#66C7B5', onPrimary:'#04201A', softBg:'#173029', softStroke:'#28453A', softText:'#B6E4D4', inputBg:'#0E1D18', dock:'rgba(18,33,29,.90)', shadow:'none' }
  },
  amber: {
    name: '暖橘', tag: '温暖食光琥珀',
    light: { bg:'#FBF6F1', surface:'#FFFFFF', stroke:'#EADFD3', navy:'#5A2E0B', ink:'#33251B', muted:'#6E5A48', accent:'#B45309', onPrimary:'#FFFFFF', softBg:'#FCEBD8', softStroke:'#F0D3AC', softText:'#7A3D06', inputBg:'#FFFAF5', dock:'rgba(255,255,255,.90)', shadow:'0 2px 12px rgba(0,0,0,.04)' },
    dark:  { bg:'#17110B', surface:'#241A11', stroke:'#3A2C1E', navy:'#F6E9D8', ink:'#F2E8DB', muted:'#BFA98F', accent:'#E5A65B', onPrimary:'#2A1503', softBg:'#33240F', softStroke:'#4C3620', softText:'#F1CD98', inputBg:'#1C140D', dock:'rgba(36,26,17,.90)', shadow:'none' }
  },
  violet: {
    name: '紫藤', tag: '优雅冷静淡紫',
    light: { bg:'#F6F3FA', surface:'#FFFFFF', stroke:'#E2DAEE', navy:'#33195E', ink:'#251B33', muted:'#635A73', accent:'#6D28D9', onPrimary:'#FFFFFF', softBg:'#EFE7FB', softStroke:'#D6C4F0', softText:'#4C1D95', inputBg:'#FAF7FD', dock:'rgba(255,255,255,.90)', shadow:'0 2px 12px rgba(0,0,0,.04)' },
    dark:  { bg:'#100C17', surface:'#1B1526', stroke:'#2E2540', navy:'#EDE5F7', ink:'#EDE7F4', muted:'#AC9DBF', accent:'#B69AE8', onPrimary:'#180B2E', softBg:'#271B3C', softStroke:'#3B2C57', softText:'#DCCBF3', inputBg:'#140F1D', dock:'rgba(27,21,38,.90)', shadow:'none' }
  },
  graphite: {
    name: '石墨', tag: '低饱和中性灰',
    light: { bg:'#F2F3F5', surface:'#FFFFFF', stroke:'#DCDFE4', navy:'#1A1D23', ink:'#181B21', muted:'#58606D', accent:'#334155', onPrimary:'#FFFFFF', softBg:'#E8EAEE', softStroke:'#CFD4DC', softText:'#1F2937', inputBg:'#F7F8FA', dock:'rgba(255,255,255,.90)', shadow:'0 2px 12px rgba(0,0,0,.04)' },
    dark:  { bg:'#0B0D11', surface:'#16191F', stroke:'#2A2E37', navy:'#E8EAF0', ink:'#E9ECF2', muted:'#9BA3B0', accent:'#A9B6CC', onPrimary:'#0B1018', softBg:'#1D222B', softStroke:'#333A47', softText:'#D5DCE8', inputBg:'#101319', dock:'rgba(22,25,31,.90)', shadow:'none' }
  }
};
