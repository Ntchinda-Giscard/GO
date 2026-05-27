package main

import "fmt"

func Arrays() {
	var a [3]int
	var r [3]int = [3]int{1, 2, 3}
	var q [3]int = [3]int{1, 2}
	p := [...]int{1, 2, 3}

	fmt.Printf("First element = %v\n", a[0])
	fmt.Printf("Last element = %v\n", a[len(a)-1])
	fmt.Printf("New arrays %v, %v, %v\n", r, q, p)
}
