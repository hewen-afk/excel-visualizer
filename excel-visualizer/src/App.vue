<template>
  <div class="excel-visualizer">
    <!-- 顶部导航栏 -->
    <header class="header">
      <div class="logo">
        <i class="el-icon-data-analysis"></i>
        <span>Excel 数据可视化分析工具</span>
      </div>
      <div class="actions">
        <el-upload
          :auto-upload="false"
          :show-file-list="false"
          accept=".xlsx,.xls"
          :on-change="handleFileChange"
        >
          <el-button type="primary" icon="el-icon-upload">上传Excel</el-button>
        </el-upload>
        <el-button icon="el-icon-delete" @click="clearData">清空数据</el-button>
      </div>
    </header>

    <!-- 主体内容 -->
    <div class="main-container" v-if="sheets.length > 0">
      <!-- 左侧边栏 - Sheet列表 -->
      <aside class="left-sidebar">
        <div class="sheet-list">
          <div class="section-title">Sheet页</div>
          <el-menu :default-active="activeSheet" @select="handleSheetChange">
            <el-menu-item
              v-for="(sheet, index) in sheets"
              :key="index"
              :index="String(index)"
            >
              <i class="el-icon-document"></i>
              <span>{{ sheet.name }}</span>
            </el-menu-item>
          </el-menu>
        </div>
      </aside>

      <!-- 中间主区域 -->
      <main class="content">
        <!-- 原始数据表格 -->
        <div class="data-table-section">
          <div class="section-header">
            <span class="section-title">原始数据 ({{ currentSheetName }})</span>
            <span class="data-info">共 {{ currentData.length }} 条数据</span>
          </div>
          <el-table
            :data="paginatedData"
            border
            stripe
            max-height="400"
            style="width: 100%"
          >
            <el-table-column
              v-for="col in currentColumns"
              :key="col"
              :prop="col"
              :label="col"
              sortable
              min-width="120"
            />
          </el-table>
          <el-pagination
            v-model:current-page="currentPage"
            v-model:page-size="pageSize"
            :page-sizes="[10, 20, 50, 100]"
            :total="currentData.length"
            layout="total, sizes, prev, pager, next, jumper"
            style="margin-top: 16px; text-align: right;"
          />
        </div>

        <!-- 统计结果区域 -->
        <div v-if="statisticsData.length > 0" class="statistics-section">
          <div class="section-header">
            <span class="section-title">统计结果</span>
            <div class="chart-controls">
              <el-radio-group v-model="chartType" size="small">
                <el-radio-button label="table">表格</el-radio-button>
                <el-radio-button label="bar">柱状图</el-radio-button>
                <el-radio-button label="line">折线图</el-radio-button>
                <el-radio-button label="pie">饼图</el-radio-button>
              </el-radio-group>
              <el-button
                size="small"
                icon="el-icon-download"
                @click="exportResult"
                style="margin-left: 16px;"
              >
                导出
              </el-button>
            </div>
          </div>

          <!-- 统计表格 -->
          <el-table
            v-if="chartType === 'table'"
            :data="statisticsData"
            border
            stripe
            style="width: 100%"
          >
            <el-table-column
              v-for="col in statisticsColumns"
              :key="col"
              :prop="col"
              :label="col"
              sortable
            />
          </el-table>

          <!-- 图表展示 -->
          <div v-else ref="chartContainer" style="width: 100%; height: 400px;"></div>
        </div>
      </main>

      <!-- 右侧边栏 - 字段配置 -->
      <aside class="right-sidebar">
        <div class="field-config">
          <div class="section-title">字段配置</div>
          
          <!-- 所有字段列表 -->
          <div class="field-list">
            <div class="field-header">可用字段</div>
            <div class="field-items">
              <div
                v-for="field in availableFields"
                :key="field"
                class="field-item"
                draggable="true"
                @dragstart="handleDragStart($event, field)"
              >
                {{ field }}
              </div>
            </div>
          </div>

          <!-- 维度字段区 -->
          <div
            class="drop-zone dimension-zone"
            @dragover.prevent
            @drop="handleDrop($event, 'dimension')"
          >
            <div class="drop-header">
              <span>维度字段</span>
              <el-button
                v-if="dimensionFields.length > 0"
                type="text"
                size="small"
                @click="dimensionFields = []"
              >清空</el-button>
            </div>
            <div class="drop-items">
              <el-tag
                v-for="field in dimensionFields"
                :key="field"
                closable
                @close="removeField('dimension', field)"
                class="field-tag"
              >{{ field }}</el-tag>
              <span v-if="dimensionFields.length === 0" class="placeholder">
                拖拽字段到此处
              </span>
            </div>
          </div>

          <!-- 数值字段区 -->
          <div
            class="drop-zone value-zone"
            @dragover.prevent
            @drop="handleDrop($event, 'value')"
          >
            <div class="drop-header">
              <span>数值字段</span>
              <el-button
                v-if="valueFields.length > 0"
                type="text"
                size="small"
                @click="valueFields = []"
              >清空</el-button>
            </div>
            <div class="drop-items">
              <div
                v-for="field in valueFields"
                :key="field.name"
                class="value-field-item"
              >
                <el-tag closable @close="removeField('value', field.name)">
                  {{ field.name }}
                </el-tag>
                <el-select
                  v-model="field.agg"
                  size="small"
                  style="width: 100px; margin-left: 8px;"
                >
                  <el-option label="求和" value="sum" />
                  <el-option label="计数" value="count" />
                  <el-option label="平均值" value="avg" />
                  <el-option label="最大值" value="max" />
                  <el-option label="最小值" value="min" />
                </el-select>
              </div>
              <span v-if="valueFields.length === 0" class="placeholder">
                拖拽字段到此处
              </span>
            </div>
          </div>

          <!-- 计算按钮 -->
          <el-button
            type="primary"
            size="large"
            @click="calculateStatistics"
            :disabled="valueFields.length === 0"
            style="width: 100%; margin-top: 20px;"
          >
            <i class="el-icon-data-analysis" style="margin-right: 8px;"></i>
            计算统计
          </el-button>
          
          <div class="tip-text">
            <i class="el-icon-info"></i>
            <span>维度字段可选，数值字段必填</span>
          </div>
        </div>
      </aside>
    </div>

    <!-- 空状态 -->
    <div v-else class="empty-state">
      <i class="el-icon-document"></i>
      <p>请上传Excel文件开始分析</p>
    </div>
  </div>
</template>

<script>
import { ref, computed, watch, nextTick } from 'vue'
import * as XLSX from 'xlsx'
import * as echarts from 'echarts'
import { ElMessage } from 'element-plus'
import { saveAs } from 'file-saver'

export default {
  name: 'ExcelVisualizer',
  setup() {
    // 数据状态
    const sheets = ref([])
    const activeSheet = ref('0')
    const currentData = ref([])
    const currentColumns = ref([])
    const currentPage = ref(1)
    const pageSize = ref(20)
    
    // 拖拽字段状态
    const dimensionFields = ref([])
    const valueFields = ref([])
    const draggedField = ref(null)
    
    // 统计结果状态
    const statisticsData = ref([])
    const statisticsColumns = ref([])
    const chartType = ref('table')
    const chartInstance = ref(null)
    const chartContainer = ref(null)

    // 计算属性
    const currentSheetName = computed(() => {
      const index = parseInt(activeSheet.value)
      return sheets.value[index]?.name || ''
    })

    const availableFields = computed(() => {
      return currentColumns.value.filter(col => {
        return !dimensionFields.value.includes(col) && 
               !valueFields.value.find(v => v.name === col)
      })
    })

    const paginatedData = computed(() => {
      const start = (currentPage.value - 1) * pageSize.value
      const end = start + pageSize.value
      return currentData.value.slice(start, end)
    })

    // 文件上传处理
    const handleFileChange = (file) => {
      const reader = new FileReader()
      reader.onload = (e) => {
        try {
          const data = new Uint8Array(e.target.result)
          const workbook = XLSX.read(data, { type: 'array' })
          
          sheets.value = workbook.SheetNames.map(name => {
            const worksheet = workbook.Sheets[name]
            const jsonData = XLSX.utils.sheet_to_json(worksheet, { header: 1 })
            
            if (jsonData.length === 0) {
              return { name, data: [], columns: [] }
            }
            
            const columns = jsonData[0].map(col => String(col || '').trim())
            const rows = jsonData.slice(1).map(row => {
              const obj = {}
              columns.forEach((col, idx) => {
                obj[col] = row[idx] || ''
              })
              return obj
            })
            
            return { name, data: rows, columns }
          })
          
          activeSheet.value = '0'
          handleSheetChange('0')
          
          ElMessage.success('文件解析成功！')
        } catch (error) {
          ElMessage.error('文件解析失败：' + error.message)
        }
      }
      reader.readAsArrayBuffer(file.raw)
    }

    // Sheet切换
    const handleSheetChange = (index) => {
      activeSheet.value = index
      const sheet = sheets.value[parseInt(index)]
      currentData.value = sheet.data || []
      currentColumns.value = sheet.columns || []
      currentPage.value = 1
      
      // 清空统计配置
      dimensionFields.value = []
      valueFields.value = []
      statisticsData.value = []
      statisticsColumns.value = []
    }

    // 清空数据
    const clearData = () => {
      sheets.value = []
      activeSheet.value = '0'
      currentData.value = []
      currentColumns.value = []
      dimensionFields.value = []
      valueFields.value = []
      statisticsData.value = []
      statisticsColumns.value = []
      ElMessage.success('数据已清空')
    }

    // 拖拽处理
    const handleDragStart = (e, field) => {
      draggedField.value = field
      e.dataTransfer.effectAllowed = 'move'
    }

    const handleDrop = (e, type) => {
      e.preventDefault()
      const field = draggedField.value
      
      if (!field) return
      
      if (type === 'dimension') {
        if (!dimensionFields.value.includes(field)) {
          dimensionFields.value.push(field)
        }
      } else if (type === 'value') {
        if (!valueFields.value.find(v => v.name === field)) {
          valueFields.value.push({
            name: field,
            agg: 'sum'
          })
        }
      }
      
      draggedField.value = null
    }

    const removeField = (type, fieldName) => {
      if (type === 'dimension') {
        dimensionFields.value = dimensionFields.value.filter(f => f !== fieldName)
      } else {
        valueFields.value = valueFields.value.filter(f => f.name !== fieldName)
      }
    }

    // 统计计算
    const calculateStatistics = () => {
      if (valueFields.value.length === 0) {
        ElMessage.warning('请至少配置一个数值字段')
        return
      }

      // 判断是否有维度字段
      const hasDimension = dimensionFields.value.length > 0

      if (hasDimension) {
        // 按维度分组统计
        const groupedData = {}
        
        currentData.value.forEach(row => {
          // 生成维度键
          const dimKey = dimensionFields.value.map(f => row[f] || '').join(' - ')
          
          if (!groupedData[dimKey]) {
            groupedData[dimKey] = {
              _count: 0,
              _values: {}
            }
            dimensionFields.value.forEach(f => {
              groupedData[dimKey][f] = row[f] || ''
            })
          }
          
          groupedData[dimKey]._count++
          
          // 统计数值字段
          valueFields.value.forEach(vf => {
            const val = parseFloat(row[vf.name]) || 0
            if (!groupedData[dimKey]._values[vf.name]) {
              groupedData[dimKey]._values[vf.name] = {
                sum: 0,
                count: 0,
                values: []
              }
            }
            groupedData[dimKey]._values[vf.name].sum += val
            groupedData[dimKey]._values[vf.name].count++
            groupedData[dimKey]._values[vf.name].values.push(val)
          })
        })

        // 生成统计结果
        statisticsData.value = Object.values(groupedData).map(group => {
          const result = {}
          
          // 添加维度字段
          dimensionFields.value.forEach(f => {
            result[f] = group[f]
          })
          
          // 添加数值字段计算结果
          valueFields.value.forEach(vf => {
            const stats = group._values[vf.name]
            let value = 0
            
            switch (vf.agg) {
              case 'sum':
                value = stats.sum
                break
              case 'count':
                value = stats.count
                break
              case 'avg':
                value = stats.sum / stats.count
                break
              case 'max':
                value = Math.max(...stats.values)
                break
              case 'min':
                value = Math.min(...stats.values)
                break
            }
            
            result[`${vf.name}(${vf.agg})`] = parseFloat(value.toFixed(2))
          })
          
          return result
        })

        // 生成列名
        statisticsColumns.value = [
          ...dimensionFields.value,
          ...valueFields.value.map(vf => `${vf.name}(${vf.agg})`)
        ]
      } else {
        // 全局统计（无维度）
        const globalStats = {
          _count: 0,
          _values: {}
        }
        
        currentData.value.forEach(row => {
          globalStats._count++
          
          // 统计数值字段
          valueFields.value.forEach(vf => {
            const val = parseFloat(row[vf.name]) || 0
            if (!globalStats._values[vf.name]) {
              globalStats._values[vf.name] = {
                sum: 0,
                count: 0,
                values: []
              }
            }
            globalStats._values[vf.name].sum += val
            globalStats._values[vf.name].count++
            globalStats._values[vf.name].values.push(val)
          })
        })

        // 生成全局统计结果
        const result = {
          '统计项': '全局统计'
        }
        
        valueFields.value.forEach(vf => {
          const stats = globalStats._values[vf.name]
          let value = 0
          
          switch (vf.agg) {
            case 'sum':
              value = stats.sum
              break
            case 'count':
              value = stats.count
              break
            case 'avg':
              value = stats.sum / stats.count
              break
            case 'max':
              value = Math.max(...stats.values)
              break
            case 'min':
              value = Math.min(...stats.values)
              break
          }
          
          result[`${vf.name}(${vf.agg})`] = parseFloat(value.toFixed(2))
        })

        statisticsData.value = [result]

        // 生成列名
        statisticsColumns.value = [
          '统计项',
          ...valueFields.value.map(vf => `${vf.name}(${vf.agg})`)
        ]
      }

      ElMessage.success('统计计算完成！')
    }

    // 图表渲染
    watch([chartType, statisticsData], async () => {
      if (chartType.value === 'table' || statisticsData.value.length === 0) {
        return
      }

      await nextTick()
      
      if (!chartContainer.value) return
      
      if (chartInstance.value) {
        chartInstance.value.dispose()
      }

      chartInstance.value = echarts.init(chartContainer.value)
      
      const hasDimension = dimensionFields.value.length > 0
      
      let option = {}

      if (hasDimension) {
        // 有维度字段的情况
        const dimension = dimensionFields.value[0]
        const valueField = statisticsColumns.value[dimensionFields.value.length]
        
        const chartData = statisticsData.value.map(item => ({
          name: item[dimension],
          value: item[valueField]
        }))

        if (chartType.value === 'pie') {
          option = {
            title: {
              text: `${dimension} - ${valueField}`,
              left: 'center'
            },
            tooltip: {
              trigger: 'item',
              formatter: '{b}: {c} ({d}%)'
            },
            legend: {
              orient: 'vertical',
              left: 'left',
              top: 'middle'
            },
            series: [{
              type: 'pie',
              radius: '50%',
              data: chartData,
              emphasis: {
                itemStyle: {
                  shadowBlur: 10,
                  shadowOffsetX: 0,
                  shadowColor: 'rgba(0, 0, 0, 0.5)'
                }
              }
            }]
          }
        } else {
          option = {
            title: {
              text: `${dimension} - ${valueField}`,
              left: 'center'
            },
            tooltip: {
              trigger: 'axis'
            },
            xAxis: {
              type: 'category',
              data: chartData.map(d => d.name),
              axisLabel: {
                rotate: 45,
                interval: 0
              }
            },
            yAxis: {
              type: 'value'
            },
            series: [{
              data: chartData.map(d => d.value),
              type: chartType.value,
              smooth: true,
              itemStyle: {
                color: '#5470c6'
              },
              label: {
                show: true,
                position: 'top'
              }
            }]
          }
        }
      } else {
        // 无维度字段 - 全局统计，显示多个数值字段的对比
        const chartData = valueFields.value.map(vf => ({
          name: `${vf.name}(${vf.agg})`,
          value: statisticsData.value[0][`${vf.name}(${vf.agg})`]
        }))

        if (chartType.value === 'pie') {
          option = {
            title: {
              text: '全局统计',
              left: 'center'
            },
            tooltip: {
              trigger: 'item',
              formatter: '{b}: {c} ({d}%)'
            },
            legend: {
              orient: 'vertical',
              left: 'left',
              top: 'middle'
            },
            series: [{
              type: 'pie',
              radius: '50%',
              data: chartData,
              emphasis: {
                itemStyle: {
                  shadowBlur: 10,
                  shadowOffsetX: 0,
                  shadowColor: 'rgba(0, 0, 0, 0.5)'
                }
              }
            }]
          }
        } else {
          option = {
            title: {
              text: '全局统计',
              left: 'center'
            },
            tooltip: {
              trigger: 'axis'
            },
            xAxis: {
              type: 'category',
              data: chartData.map(d => d.name),
              axisLabel: {
                rotate: 30,
                interval: 0
              }
            },
            yAxis: {
              type: 'value'
            },
            series: [{
              data: chartData.map(d => d.value),
              type: chartType.value,
              smooth: true,
              itemStyle: {
                color: '#5470c6'
              },
              label: {
                show: true,
                position: 'top'
              }
            }]
          }
        }
      }

      chartInstance.value.setOption(option)
    })

    // 导出功能
    const exportResult = () => {
      if (chartType.value === 'table') {
        // 导出Excel
        const ws = XLSX.utils.json_to_sheet(statisticsData.value)
        const wb = XLSX.utils.book_new()
        XLSX.utils.book_append_sheet(wb, ws, '统计结果')
        const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' })
        const blob = new Blob([wbout], { type: 'application/octet-stream' })
        saveAs(blob, `统计结果_${new Date().getTime()}.xlsx`)
        ElMessage.success('Excel导出成功！')
      } else {
        // 导出图片
        if (chartInstance.value) {
          const url = chartInstance.value.getDataURL({
            type: 'png',
            pixelRatio: 2,
            backgroundColor: '#fff'
          })
          const link = document.createElement('a')
          link.download = `统计图表_${new Date().getTime()}.png`
          link.href = url
          link.click()
          ElMessage.success('图片导出成功！')
        }
      }
    }

    return {
      // 状态
      sheets,
      activeSheet,
      currentData,
      currentColumns,
      currentPage,
      pageSize,
      dimensionFields,
      valueFields,
      availableFields,
      paginatedData,
      statisticsData,
      statisticsColumns,
      chartType,
      chartContainer,
      currentSheetName,
      
      // 方法
      handleFileChange,
      handleSheetChange,
      clearData,
      handleDragStart,
      handleDrop,
      removeField,
      calculateStatistics,
      exportResult
    }
  }
}
</script>

<style scoped>
.excel-visualizer {
  height: 100vh;
  display: flex;
  flex-direction: column;
  background: #f5f7fa;
}

/* 顶部导航栏 */
.header {
  height: 64px;
  background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
  border-bottom: none;
  display: flex;
  justify-content: space-between;
  align-items: center;
  padding: 0 32px;
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.1);
}

.logo {
  display: flex;
  align-items: center;
  font-size: 20px;
  font-weight: 600;
  color: #fff;
}

.logo i {
  font-size: 28px;
  margin-right: 12px;
  color: #fff;
}

.actions {
  display: flex;
  gap: 12px;
}

.actions .el-button {
  border-color: rgba(255, 255, 255, 0.3);
  color: #fff;
}

.actions .el-button:hover {
  background: rgba(255, 255, 255, 0.1);
  border-color: rgba(255, 255, 255, 0.5);
}

.actions .el-button--primary {
  background: rgba(255, 255, 255, 0.2);
  border-color: rgba(255, 255, 255, 0.4);
}

/* 主体容器 */
.main-container {
  flex: 1;
  display: flex;
  overflow: hidden;
}

/* 左侧边栏 */
.left-sidebar {
  width: 220px;
  background: #fff;
  border-right: 1px solid #e4e7ed;
  overflow-y: auto;
}

.sheet-list {
  padding: 16px;
}

.section-title {
  font-size: 16px;
  font-weight: 600;
  color: #303133;
  margin-bottom: 12px;
}

.sheet-list .section-title {
  font-size: 14px;
}

.section-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 16px;
  padding-bottom: 12px;
  border-bottom: 2px solid #f0f0f0;
}

.section-header .section-title {
  margin-bottom: 0;
  font-size: 16px;
}

.data-info {
  font-size: 13px;
  color: #909399;
  background: #f5f7fa;
  padding: 4px 12px;
  border-radius: 12px;
}

/* 右侧边栏 */
.right-sidebar {
  width: 320px;
  background: #fff;
  border-left: 1px solid #e4e7ed;
  overflow-y: auto;
}

.field-config {
  padding: 16px;
  height: 100%;
}

.field-list {
  margin-bottom: 20px;
}

.field-header {
  font-size: 13px;
  color: #606266;
  margin-bottom: 10px;
  padding-left: 8px;
  font-weight: 500;
}

.field-items {
  display: flex;
  flex-wrap: wrap;
  gap: 8px;
  max-height: 200px;
  overflow-y: auto;
  padding: 8px;
  background: #fafafa;
  border-radius: 4px;
}

.field-item {
  padding: 8px 16px;
  background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
  color: #fff;
  border-radius: 16px;
  font-size: 13px;
  cursor: move;
  transition: all 0.3s;
  user-select: none;
  box-shadow: 0 2px 4px rgba(102, 126, 234, 0.3);
}

.field-item:hover {
  transform: translateY(-2px);
  box-shadow: 0 4px 8px rgba(102, 126, 234, 0.4);
}

.field-item:active {
  transform: scale(0.95);
}

.drop-zone {
  border: 2px dashed #d9d9d9;
  border-radius: 8px;
  padding: 16px;
  margin-bottom: 16px;
  min-height: 100px;
  transition: all 0.3s;
  background: #fafafa;
}

.drop-zone:hover {
  border-color: #409EFF;
  background: #f0f7ff;
}

.drop-zone.dimension-zone {
  border-color: #67c23a;
  background: #f0f9ff;
}

.drop-zone.dimension-zone:hover {
  border-color: #409EFF;
  background: #e6f7ff;
}

.drop-zone.value-zone {
  border-color: #e6a23c;
  background: #fffbf0;
}

.drop-zone.value-zone:hover {
  border-color: #409EFF;
  background: #fff7e6;
}

.drop-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 12px;
  font-size: 14px;
  color: #606266;
  font-weight: 500;
}

.drop-items {
  min-height: 48px;
  display: flex;
  flex-wrap: wrap;
  align-items: flex-start;
  gap: 8px;
}

.field-tag {
  margin: 4px 0;
}

.value-field-item {
  display: flex;
  align-items: center;
  margin: 4px 0;
  width: 100%;
}

.placeholder {
  color: #c0c4cc;
  font-size: 13px;
  font-style: italic;
}

.tip-text {
  margin-top: 16px;
  padding: 12px;
  background: #f0f7ff;
  border-radius: 4px;
  color: #606266;
  font-size: 12px;
  display: flex;
  align-items: center;
  gap: 8px;
}

.tip-text i {
  color: #409EFF;
  font-size: 14px;
}

/* 主内容区 */
.content {
  flex: 1;
  overflow-y: auto;
  padding: 24px;
  background: #f5f7fa;
}

.data-table-section,
.statistics-section {
  background: #fff;
  border-radius: 8px;
  padding: 20px;
  margin-bottom: 24px;
  box-shadow: 0 2px 8px rgba(0, 0, 0, 0.08);
}

.section-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 16px;
  padding-bottom: 12px;
  border-bottom: 1px solid #e4e7ed;
}

.data-info {
  font-size: 13px;
  color: #909399;
}

.chart-controls {
  display: flex;
  align-items: center;
}

/* 空状态 */
.empty-state {
  flex: 1;
  display: flex;
  flex-direction: column;
  justify-content: center;
  align-items: center;
  color: #909399;
}

.empty-state i {
  font-size: 64px;
  margin-bottom: 16px;
  color: #c0c4cc;
}

.empty-state p {
  font-size: 16px;
}

/* 响应式 */
@media (max-width: 1400px) {
  .left-sidebar {
    width: 200px;
  }
  .right-sidebar {
    width: 280px;
  }
}

@media (max-width: 1200px) {
  .main-container {
    flex-direction: column;
  }
  
  .left-sidebar,
  .right-sidebar {
    width: 100%;
    height: auto;
    max-height: 300px;
    border-right: none;
    border-left: none;
    border-bottom: 1px solid #e4e7ed;
  }
  
  .left-sidebar {
    border-bottom: 1px solid #e4e7ed;
  }
}
</style>