<script setup lang="ts">
import { computed, reactive, ref } from 'vue';
import { invoke } from '@tauri-apps/api/core';
import { open } from '@tauri-apps/plugin-dialog';
import { ElMessage, ElMessageBox } from 'element-plus';
import {
  DocumentChecked,
  FolderOpened,
  RefreshLeft,
  Search,
} from '@element-plus/icons-vue';

type ColumnKey =
  | 'businessNameFill'
  | 'businessNameSystem'
  | 'parentNameFill'
  | 'parentCodeSystem'
  | 'legalEntityFill'
  | 'legalEntitySystem'
  | 'formFill'
  | 'formSystem'
  | 'creditCodeFill'
  | 'creditCodeSystem'
  | 'systemCodeCol';

interface MappingRow {
  id: number;
  label: string;
  fillKey: ColumnKey;
  systemKey: ColumnKey;
  fillColumn: string;
  systemColumn: string;
  note: string;
}

interface CompareSummary {
  total: number;
  matched: number;
  mismatched: number;
  unmatchable: number;
  outputFile: string;
}

const defaultColumns: Record<ColumnKey, string> = {
  businessNameFill: 'C',
  businessNameSystem: 'C',
  parentNameFill: 'F',
  parentCodeSystem: 'G',
  legalEntityFill: 'G',
  legalEntitySystem: 'J',
  formFill: 'E',
  formSystem: 'S',
  creditCodeFill: 'H',
  creditCodeSystem: 'AC',
  systemCodeCol: 'B',
};

const form = reactive({
  fillFilePath: '',
  systemFilePath: '',
  fillStartRow: 6,
  systemStartRow: 4,
  outputDir: '',
  columns: { ...defaultColumns },
});

const loading = ref(false);
const status = ref('就绪：选择两份 Excel 文件后即可执行比对');
const lastSummary = ref<CompareSummary | null>(null);

const mappingRows = computed<MappingRow[]>(() => [
  {
    id: 1,
    label: '业务单元名称 ↔ 名称元属性值(prop_5686)',
    fillKey: 'businessNameFill',
    systemKey: 'businessNameSystem',
    fillColumn: form.columns.businessNameFill,
    systemColumn: form.columns.businessNameSystem,
    note: '核心匹配列，通过此列关联填报与系统行',
  },
  {
    id: 2,
    label: '上级业务单元名称 ↔ 上级编码元属性值(prop_5690)',
    fillKey: 'parentNameFill',
    systemKey: 'parentCodeSystem',
    fillColumn: form.columns.parentNameFill,
    systemColumn: form.columns.parentCodeSystem,
    note: '系统此列值反查系统编码列，再取名称列比对',
  },
  {
    id: 3,
    label: '所属法人/分支机构名称 ↔ 所属法人名称元属性值(prop_5693)',
    fillKey: 'legalEntityFill',
    systemKey: 'legalEntitySystem',
    fillColumn: form.columns.legalEntityFill,
    systemColumn: form.columns.legalEntitySystem,
    note: '直接比对',
  },
  {
    id: 4,
    label: '业务单元形态 ↔ 核算组织类型',
    fillKey: 'formFill',
    systemKey: 'formSystem',
    fillColumn: form.columns.formFill,
    systemColumn: form.columns.formSystem,
    note: '直接比对',
  },
  {
    id: 5,
    label: '统一社会信用代码 ↔ 统一社会信用代码',
    fillKey: 'creditCodeFill',
    systemKey: 'creditCodeSystem',
    fillColumn: form.columns.creditCodeFill,
    systemColumn: form.columns.creditCodeSystem,
    note: '直接比对',
  },
]);

function normalizeColumn(value: string) {
  return value.trim().toUpperCase();
}

function isColumnLetter(value: string) {
  return /^[A-Z]+$/.test(normalizeColumn(value));
}

function setColumn(key: ColumnKey, value: string) {
  form.columns[key] = normalizeColumn(value);
}

function validateConfig() {
  if (!form.fillFilePath) {
    throw new Error('请选择填报数据源文件');
  }
  if (!form.systemFilePath) {
    throw new Error('请选择系统数据源文件');
  }
  if (form.fillStartRow < 1 || form.systemStartRow < 1) {
    throw new Error('起始行必须大于等于 1');
  }
  for (const [key, value] of Object.entries(form.columns)) {
    if (!isColumnLetter(value)) {
      throw new Error(`列字母无效：${key} = ${value || '(空)'}`);
    }
  }
}

async function chooseExcel(target: 'fillFilePath' | 'systemFilePath') {
  const selected = await open({
    multiple: false,
    filters: [{ name: 'Excel 文件', extensions: ['xlsx', 'xls'] }],
  });

  if (typeof selected === 'string') {
    form[target] = selected;
  }
}

async function chooseOutputDir() {
  const selected = await open({
    multiple: false,
    directory: true,
  });

  if (typeof selected === 'string') {
    form.outputDir = selected;
  }
}

function resetColumns() {
  form.columns = { ...defaultColumns };
  status.value = '已恢复默认列映射';
  ElMessage.success('列映射已重置');
}

async function runComparison() {
  try {
    validateConfig();
  } catch (error) {
    ElMessage.error(error instanceof Error ? error.message : String(error));
    return;
  }

  loading.value = true;
  lastSummary.value = null;
  status.value = '正在读取数据并执行比对...';

  try {
    const summary = await invoke<CompareSummary>('compare_business_units', {
      request: {
        fillFilePath: form.fillFilePath,
        systemFilePath: form.systemFilePath,
        fillStartRow: form.fillStartRow,
        systemStartRow: form.systemStartRow,
        outputDir: form.outputDir,
        columns: form.columns,
      },
    });

    lastSummary.value = summary;
    status.value = `比对完成：系统 ${summary.total} 行，一致 ${summary.matched}，不一致 ${summary.mismatched}，无法匹配 ${summary.unmatchable}`;

    await ElMessageBox.alert(
      `系统数据源共 ${summary.total} 行\n一致：${summary.matched} 行\n不一致：${summary.mismatched} 行\n填报/系统无法匹配：${summary.unmatchable} 行\n\n结果文件：\n${summary.outputFile}`,
      '比对完成',
      { confirmButtonText: '确定', type: 'success' },
    );
  } catch (error) {
    status.value = '比对失败';
    ElMessageBox.alert(String(error), '错误', {
      confirmButtonText: '确定',
      type: 'error',
    });
  } finally {
    loading.value = false;
  }
}
</script>

<template>
  <main class="app-shell">
    <section class="workspace">
      <header class="topbar">
        <div>
          <h1>业务单元数据比对工具</h1>
          <p>读取填报数据源与系统数据源，生成带颜色标注的 Excel 比对结果。</p>
        </div>
        <el-button
          type="primary"
          size="large"
          :icon="DocumentChecked"
          :loading="loading"
          @click="runComparison"
        >
          执行比对
        </el-button>
      </header>

      <el-form label-width="150px" class="config-form" @submit.prevent>
        <section class="panel">
          <div class="panel-title">数据源配置</div>
          <div class="source-grid">
            <el-form-item label="填报数据源">
              <el-input v-model="form.fillFilePath" placeholder="请选择填报数据源 Excel 文件">
                <template #append>
                  <el-button :icon="Search" @click="chooseExcel('fillFilePath')">浏览</el-button>
                </template>
              </el-input>
            </el-form-item>

            <el-form-item label="系统数据源">
              <el-input v-model="form.systemFilePath" placeholder="请选择系统数据源 Excel 文件">
                <template #append>
                  <el-button :icon="Search" @click="chooseExcel('systemFilePath')">浏览</el-button>
                </template>
              </el-input>
            </el-form-item>

            <div class="inline-fields">
              <el-form-item label="填报起始行">
                <el-input-number v-model="form.fillStartRow" :min="1" :max="999" controls-position="right" />
              </el-form-item>
              <el-form-item label="系统起始行">
                <el-input-number v-model="form.systemStartRow" :min="1" :max="999" controls-position="right" />
              </el-form-item>
              <el-form-item label="系统编码列">
                <el-input
                  :model-value="form.columns.systemCodeCol"
                  class="column-input"
                  maxlength="4"
                  @update:model-value="setColumn('systemCodeCol', String($event))"
                />
              </el-form-item>
            </div>

            <el-form-item label="输出目录">
              <el-input v-model="form.outputDir" placeholder="留空时使用填报文件所在目录">
                <template #append>
                  <el-button :icon="FolderOpened" @click="chooseOutputDir">浏览</el-button>
                </template>
              </el-input>
            </el-form-item>
          </div>
        </section>

        <section class="panel mapping-panel">
          <div class="panel-heading">
            <div>
              <div class="panel-title">对照关系配置</div>
              <div class="hint">列字母可直接编辑，系统编码列用于解析上级业务单元名称。</div>
            </div>
            <el-button :icon="RefreshLeft" @click="resetColumns">重置默认</el-button>
          </div>

          <el-table :data="mappingRows" border height="360" class="mapping-table">
            <el-table-column prop="id" label="序号" width="64" align="center" />
            <el-table-column prop="label" label="对照项" min-width="250" />
            <el-table-column label="填报数据源列" width="142" align="center">
              <template #default="{ row }">
                <el-input
                  :model-value="row.fillColumn"
                  class="column-input"
                  maxlength="4"
                  @update:model-value="setColumn(row.fillKey, String($event))"
                />
              </template>
            </el-table-column>
            <el-table-column label="系统数据源列" width="142" align="center">
              <template #default="{ row }">
                <el-input
                  :model-value="row.systemColumn"
                  class="column-input"
                  maxlength="4"
                  @update:model-value="setColumn(row.systemKey, String($event))"
                />
              </template>
            </el-table-column>
            <el-table-column prop="note" label="说明" min-width="320" />
          </el-table>
        </section>
      </el-form>

      <footer class="statusbar">
        <span>{{ status }}</span>
        <span v-if="lastSummary" class="output-path">{{ lastSummary.outputFile }}</span>
      </footer>
    </section>
  </main>
</template>
