import { useEffect, useState } from "react"

import { api } from "@/api/client"
import type { ItemCategory } from "@/api/types"

// ePDM: класифікатор категорій змінюється рідко — один запит на сесію сторінки, спільний для
// всіх карток (перемикання між елементами не перезавантажує список).
let cache: Promise<ItemCategory[]> | null = null

function loadCategories(): Promise<ItemCategory[]> {
  if (!cache) {
    cache = api.getItemCategories().catch((err) => {
      cache = null
      throw err
    })
  }
  return cache
}

export function useItemCategories() {
  const [categories, setCategories] = useState<ItemCategory[]>([])
  const [failed, setFailed] = useState(false)

  useEffect(() => {
    let alive = true
    loadCategories()
      .then((list) => alive && setCategories(list))
      .catch(() => alive && setFailed(true))
    return () => {
      alive = false
    }
  }, [])

  return { categories, failed }
}
