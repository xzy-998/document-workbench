<template>
  <!-- 已浏览页面缩略图与完整页面导航区。 -->
  <div class="thumbnail-list">
    <button
      v-for="(_, index) in pages"
      :key="index"
      :class="{ active: page === index }"
      @click="emit('select', index)"
    >
      <img v-if="images[index]" :src="images[index]" :alt="`第 ${index + 1} 页缩略图`" /><span
        v-else
        class="page-placeholder"
        >{{ index + 1 }}</span
      ><span>第 {{ index + 1 }} 页</span>
    </button>
  </div>
</template>
<script setup>
defineProps({ pages: Array, page: Number, images: Object })
const emit = defineEmits(['select'])
</script>
<style scoped>
.thumbnail-list {
  display: flex;
  overflow-x: auto;
  margin-bottom: 20px;
  padding: 3px;
}
.thumbnail-list button {
  margin-right: 12px;
  min-width: 85px;
  padding: 7px;
  border: 1px solid #d5deea;
  border-radius: 6px;
  background: #fff;
  color: #66768a;
  font-size: 11px;
}
.thumbnail-list button.active {
  border-color: #2563eb;
  color: #2563eb;
}
.thumbnail-list img {
  width: 70px;
  height: 95px;
  object-fit: contain;
  display: block;
  margin-bottom: 6px;
}
.page-placeholder {
  width: 70px;
  height: 95px;
  display: grid;
  place-items: center;
  font-size: 22px;
  background: #f3f5f9;
  margin-bottom: 6px;
}
</style>
