package main

import "fmt"

func Arrays() {
	var a [3]int

	fmt.Printf("First element = %v\n", a[0])
	fmt.Printf("Last element = %v\n", a[len(a)-1])

	for i, v := range a {
		fmt.Printf("Index %d = %d\n", i, v)
	}
}
